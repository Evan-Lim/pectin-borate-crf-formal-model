"""Stoichiometric boron loading, IRRI safety margins, and microsite urease-inhibition analysis.

Explicitly distinguishes borax decahydrate (Na2B4O7.10H2O, 11.34 wt% B) from
anhydrous borax (Na2B4O7, 21.49 wt% B) and quantifies local microsite boron
concentrations relative to boric acid urease inhibition Ki (0.10-0.33 mM;
Breitenbach and Hausinger 1988; Benini et al. 2004).
"""

from __future__ import annotations

import numpy as np
import pandas as pd

from .thermodynamics import RHO_UREA

# Atomic and molar masses (g mol^-1)
AW_B = 10.811
MW_BORAX_DECA = 381.372
MW_BORAX_ANHYD = 201.22
F_B_DECA = (4.0 * AW_B) / MW_BORAX_DECA    # 0.11339
F_B_ANHYD = (4.0 * AW_B) / MW_BORAX_ANHYD  # 0.21491


def seasonal_boron_loading(
    urea_rate_kg_ha: float,
    w_c: float,
    w_b: float,
    hydrate: str = "decahydrate",
) -> dict[str, float]:
    """Compute exact seasonal boron mass loading and worst-case environmental concentrations.

    Note: shell mass per ha = urea_rate * w_c / (1 - w_c), because w_c is the dry
    shell mass fraction of the total coated granule (m_shell / (m_core + m_shell)).
    """
    f_b = F_B_DECA if hydrate == "decahydrate" else F_B_ANHYD
    shell_mass_kg_ha = urea_rate_kg_ha * (w_c / (1.0 - w_c))
    b_kg_ha = shell_mass_kg_ha * w_b * f_b

    # Worst-case 100% instantaneous release into 5 cm standing floodwater (500 m^3 ha^-1)
    floodwater_mg_l = (b_kg_ha * 1e6) / (500.0 * 1e3)  # mg L^-1
    # Worst-case uniform mixing into 15 cm plow layer (rho_b = 1250 kg m^-3 -> 1.875e6 kg ha^-1)
    soil_15cm_mg_kg = (b_kg_ha * 1e6) / 1.875e6
    # 10-year (20-season) zero-leaching cumulative soil B
    soil_10yr_mg_kg = 20.0 * soil_15cm_mg_kg

    return {
        "urea_rate_kg_ha": urea_rate_kg_ha,
        "w_c_pct": w_c * 100.0,
        "w_b_pct": w_b * 100.0,
        "shell_mass_kg_ha": shell_mass_kg_ha,
        "b_kg_ha": b_kg_ha,
        "floodwater_mg_l": floodwater_mg_l,
        "soil_15cm_mg_kg": soil_15cm_mg_kg,
        "soil_10yr_mg_kg": soil_10yr_mg_kg,
    }


def build_boron_safety_table() -> pd.DataFrame:
    """Reproduce the full Malaysian paddy boron stoichiometry safety matrix."""
    scenarios = [
        (80.0, 0.12, 0.08, "SBPKP base"),
        (80.0, 0.15, 0.10, "SBPKP high-load"),
        (140.0, 0.12, 0.08, "MADA average"),
        (140.0, 0.12, 0.10, "MADA high-borax"),
        (140.0, 0.15, 0.08, "MADA thick-shell"),
        (200.0, 0.12, 0.08, "High-input base"),
        (200.0, 0.15, 0.08, "High-input thick"),
        (200.0, 0.15, 0.10, "High-input max"),
    ]
    rows = []
    for urea_rate, w_c, w_b, label in scenarios:
        deca = seasonal_boron_loading(urea_rate, w_c, w_b, "decahydrate")
        anhyd = seasonal_boron_loading(urea_rate, w_c, w_b, "anhydrous")
        rows.append(
            {
                "scenario": label,
                "urea_rate_kg_ha": urea_rate,
                "w_c_pct": w_c * 100.0,
                "w_b_pct": w_b * 100.0,
                "shell_mass_kg_ha": round(deca["shell_mass_kg_ha"], 2),
                "b_deca_kg_ha": round(deca["b_kg_ha"], 4),
                "b_anhyd_kg_ha": round(anhyd["b_kg_ha"], 4),
                "floodwater_b_deca_mg_l": round(deca["floodwater_mg_l"], 3),
                "soil_15cm_b_deca_mg_kg": round(deca["soil_15cm_mg_kg"], 4),
                "soil_10yr_b_deca_mg_kg": round(deca["soil_10yr_mg_kg"], 3),
                "pass_035_deca": deca["b_kg_ha"] <= 0.35,
                "pass_035_anhyd": anhyd["b_kg_ha"] <= 0.35,
            }
        )
    return pd.DataFrame(rows)


def microsite_urease_inhibition_check(
    r_c: float = 1.5e-3,
    w_c: float = 0.12,
    w_b: float = 0.08,
    leach_frac: float = 0.10,
    ki_mm: float = 0.20,
) -> dict[str, float]:
    """Compute local microsite [B] (mM) and [B]/Ki ratio around a single coated granule.

    Evaluates two physical microsite control volumes:
    1. 1.0 mm concentric aqueous boundary shell around the granule (r_c to r_c + 1 mm).
    2. 5.0 mm radius hemispherical saturated soil pore zone (porosity = 0.50).
    """
    v_core = (4.0 / 3.0) * np.pi * r_c**3
    m_core = RHO_UREA * v_core
    m_shell = m_core * (w_c / (1.0 - w_c))
    moles_b_total = 4.0 * (w_b * m_shell) / (MW_BORAX_DECA * 1e-3)
    moles_b_leached = leach_frac * moles_b_total

    # 1 mm concentric water shell around granule
    v_shell_1mm = (4.0 / 3.0) * np.pi * ((r_c + 1.0e-3) ** 3 - r_c**3)  # m^3
    conc_1mm_mm = (moles_b_leached / v_shell_1mm)  # mol m^-3 == mM

    # 5 mm soil hemisphere (porosity 0.50, excluding granule volume)
    v_hemi_5mm_water = 0.50 * (0.5 * (4.0 / 3.0) * np.pi * (5.0e-3) ** 3 - 0.5 * v_core)
    conc_5mm_mm = moles_b_leached / v_hemi_5mm_water  # mM

    return {
        "moles_b_total_umol": moles_b_total * 1e6,
        "moles_b_leached_umol": moles_b_leached * 1e6,
        "conc_1mm_shell_mM": conc_1mm_mm,
        "ratio_1mm_to_Ki": conc_1mm_mm / ki_mm,
        "conc_5mm_hemi_mM": conc_5mm_mm,
        "ratio_5mm_to_Ki": conc_5mm_mm / ki_mm,
    }
