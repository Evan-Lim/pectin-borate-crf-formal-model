"""Automated unit and grid-convergence test suite for the pectin-borate CRF Formal Model."""

from __future__ import annotations

import numpy as np
import pytest

from src.boron_mass_balance import build_boron_safety_table, microsite_urease_inhibition_check
from src.core_shell_pde import ModelParams, compute_geometry, run_simulation
from src.empirical_fits import fit_empirical_models
from src.thermodynamics import (
    c_sat_urea,
    d0_urea_water,
    frac_borate,
    frac_nh3,
    pka_ammonium,
    pkb_boric_acid,
)


def test_thermodynamic_reference_values() -> None:
    """Verify thermodynamic functions at 25, 30, and 35 C against literature values."""
    assert pka_ammonium(25.0) == pytest.approx(9.2464, abs=1e-3)
    assert pka_ammonium(30.0) == pytest.approx(9.0953, abs=1e-3)
    assert pka_ammonium(35.0) == pytest.approx(8.9492, abs=1e-3)

    assert frac_nh3(9.0, 25.0) == pytest.approx(0.3619, abs=2e-3)
    assert frac_nh3(9.0, 35.0) == pytest.approx(0.5292, abs=2e-3)

    assert pkb_boric_acid(25.0) == pytest.approx(9.2364, abs=1e-3)
    assert pkb_boric_acid(30.0) == pytest.approx(9.1975, abs=1e-3)
    assert pkb_boric_acid(35.0) == pytest.approx(9.1627, abs=1e-3)

    assert frac_borate(9.0, 25.0) == pytest.approx(0.3672, abs=2e-3)
    assert d0_urea_water(25.0) == pytest.approx(1.380e-9, rel=1e-4)
    assert d0_urea_water(35.0) == pytest.approx(1.763e-9, rel=5e-3)
    assert c_sat_urea(25.0) == pytest.approx(624.0, abs=0.5)
    assert c_sat_urea(35.0) == pytest.approx(698.0, abs=0.5)


def test_geometry_mass_volume_consistency() -> None:
    """Verify dry shell thickness across 10, 12, and 15 wt% shells on 1.5 mm prills."""
    expected_um = {0.10: 44.5, 0.12: 54.3, 0.15: 69.5}
    for w_c, exp_um in expected_um.items():
        geom = compute_geometry(ModelParams(w_c=w_c))
        assert geom["delta_dry"] * 1e6 == pytest.approx(exp_um, abs=0.3)
        assert geom["rho_s"] == pytest.approx(1603.8, abs=1.0)


def test_mass_conservation_and_grid_convergence() -> None:
    """Verify mass conservation (<1e-8%) and FVM grid convergence (N=10, 20, 40, 80)."""
    rels = {}
    for n_cells in (10, 20, 40, 80):
        res = run_simulation(ModelParams(alpha=0.10, n_cells=n_cells, t_end_h=72.0))
        assert res["max_mass_err_pct"] < 1e-8
        rels[n_cells] = res["rel_72h_pct"]

    # Difference between N=20 and N=80 must be < 0.05 percentage points
    assert abs(rels[20] - rels[80]) < 0.05


def test_contraction_thinning_tradeoff_directionality() -> None:
    """Verify that simple steric contraction accelerates release while Lustig-Peppas slows it."""
    null_res = run_simulation(ModelParams(alpha=0.0, constitutive_law="lustig_peppas", t_end_h=72.0))
    lp_res = run_simulation(ModelParams(alpha=0.10, constitutive_law="lustig_peppas", t_end_h=72.0))
    steric_res = run_simulation(ModelParams(alpha=0.10, constitutive_law="steric", t_end_h=72.0))

    assert lp_res["rel_72h_pct"] < null_res["rel_72h_pct"] - 10.0
    assert steric_res["rel_72h_pct"] > null_res["rel_72h_pct"] + 5.0


def test_empirical_fit_and_boron_safety() -> None:
    """Verify Korsmeyer-Peppas fitting and boron stoichiometry safety checks."""
    res = run_simulation(ModelParams(alpha=0.10, t_end_h=168.0))
    fits = fit_empirical_models(res["t_h"], res["release_frac"])
    assert fits["kp_r2"] > 0.99
    assert fits["higuchi_r2"] < 0.90

    df_b = build_boron_safety_table()
    mada_base = df_b[df_b["scenario"] == "MADA average"].iloc[0]
    assert mada_base["b_deca_kg_ha"] == pytest.approx(0.173, abs=0.005)
    assert bool(mada_base["pass_035_deca"]) is True

    ms = microsite_urease_inhibition_check()
    assert ms["ratio_1mm_to_Ki"] > 10.0
    assert ms["ratio_5mm_to_Ki"] > 3.0
