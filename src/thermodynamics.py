"""Temperature-dependent thermodynamic functions for aqueous urea, ammonia, and borate systems.

References:
- Emerson K, Russo RC, Lund RE, Thurston RV (1975) Journal of the Fisheries Research Board of Canada 32: 2379-2383.
- Millero FJ (1979) Geochimica et Cosmochimica Acta 43(10): 1651-1661.
- Dickson AG (1990) Deep Sea Research Part A. Oceanographic Research Papers 37(5): 755-769.
- Gosting LJ, Akeley DF (1952) Journal of the American Chemical Society 74(8): 2058-2060.
- Longsworth LG (1954) The Journal of Physical Chemistry 58(9): 770-773.
- Lee FM, Lahti LE (1972) Journal of Chemical and Engineering Data 17(3): 304-306.
"""

from __future__ import annotations

import numpy as np

R_GAS = 8.314462618  # J mol^-1 K^-1
T_REF = 298.15       # K (25.0 deg C)
M_UREA = 0.060056    # kg mol^-1
RHO_UREA = 1323.0    # kg m^-3 (solid crystal urea)


def pka_ammonium(temp_c: float | np.ndarray) -> float | np.ndarray:
    """Equilibrium pKa of NH4+ / NH3 in freshwater (Emerson et al. 1975)."""
    temp_k = np.asarray(temp_c, dtype=float) + 273.15
    val = 0.09018 + 2729.92 / temp_k
    return float(val) if np.ndim(temp_c) == 0 else val


def frac_nh3(ph: float | np.ndarray, temp_c: float | np.ndarray = 25.0) -> float | np.ndarray:
    """Equilibrium mole fraction of un-ionised aqueous NH3."""
    pka = pka_ammonium(temp_c)
    val = 1.0 / (1.0 + np.power(10.0, pka - np.asarray(ph, dtype=float)))
    return float(val) if (np.ndim(ph) == 0 and np.ndim(temp_c) == 0) else val


def pkb_boric_acid(temp_c: float | np.ndarray, delta_pkb: float = 0.0) -> float | np.ndarray:
    """Freshwater pKB0 of boric acid B(OH)3 / B(OH)4- (Millero 1979; Dickson 1990).

    Optional delta_pkb shift (default 0.0) allows sensitivity analysis for
    apparent pKB lowering due to cis-diol complexation or ionic strength.
    """
    temp_k = np.asarray(temp_c, dtype=float) + 273.15
    # Freshwater limit (S = 0) of the thermodynamic dissociation polynomial:
    # pKB0(25 C) = 9.2364, pKB0(30 C) = 9.1975, pKB0(35 C) = 9.1627
    val = -60.0439 + 3709.084 / temp_k + 9.976213 * np.log(temp_k) + delta_pkb
    return float(val) if np.ndim(temp_c) == 0 else val


def frac_borate(
    ph: float | np.ndarray,
    temp_c: float | np.ndarray = 25.0,
    delta_pkb: float = 0.0,
) -> float | np.ndarray:
    """Equilibrium mole fraction of tetrahedral tetrahydroxyborate B(OH)4-."""
    pkb = pkb_boric_acid(temp_c, delta_pkb=delta_pkb)
    val = 1.0 / (1.0 + np.power(10.0, pkb - np.asarray(ph, dtype=float)))
    return float(val) if (np.ndim(ph) == 0 and np.ndim(temp_c) == 0) else val


def d0_urea_water(temp_c: float | np.ndarray) -> float | np.ndarray:
    """Infinite-dilution diffusivity of urea in water (m^2 s^-1).

    Anchored at 1.380e-9 m^2 s^-1 at 25 C (Gosting and Akeley 1952) with
    activation energy Ea = 18.7 kJ mol^-1 (Longsworth 1954).
    """
    temp_k = np.asarray(temp_c, dtype=float) + 273.15
    ea = 18700.0  # J mol^-1
    val = 1.380e-9 * np.exp(-(ea / R_GAS) * (1.0 / temp_k - 1.0 / T_REF))
    return float(val) if np.ndim(temp_c) == 0 else val


def c_sat_urea(temp_c: float | np.ndarray) -> float | np.ndarray:
    """Volumetric saturation concentration of urea in water (kg m^-3).

    Derived from aqueous solubility (Lee and Lahti 1972) multiplied by saturated
    aqueous urea solution density across 20-40 C: 624.0 kg m^-3 (10.39 M) at 25 C.
    """
    val = 624.0 + 7.4 * (np.asarray(temp_c, dtype=float) - 25.0)
    return float(val) if np.ndim(temp_c) == 0 else val
