# Pectin–RHA Nanosilica–Borate Core–Shell Urea Coating Formal Model (v1.0.0)

[![DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.25647933.svg)](https://doi.org/10.5281/zenodo.25647933)

Reproducible Python implementation accompanying the Formal Model manuscript submitted to *Agricultural and Environmental Modelling* (AEM) by **Evan Lim Hong Yan** (ORCID `0009-0002-2011-8076`) and **Tan Yun En** (ORCID `0009-0001-0539-3726`), Department of Electrical Engineering, Faculty of Engineering, University of Malaya, Kuala Lumpur, Malaysia.

- **Development repository:** https://github.com/Evan-Lim/pectin-borate-crf-formal-model
- **Permanent Zenodo archive:** https://doi.org/10.5281/zenodo.25647933

## Overview

This repository provides a mass-conserving moving-boundary finite-volume method-of-lines (FVM-MOL) spherical partial differential equation solver for a hypothesised pH-responsive pectin–rice-husk-ash (RHA) nanosilica–borate core–shell urea coating under tropical flooded-paddy conditions.

Core modules:

- `src/thermodynamics.py` Temperature-dependent equilibria for ammonium (`Emerson et al. 1975`), freshwater boric acid (`Millero 1979`, `Dickson 1990`), aqueous urea diffusivity (`Gosting and Akeley 1952`, `Longsworth 1954`), and urea saturation (`Lee and Lahti 1972`).
- `src/core_shell_pde.py` Coupled spherical FVM-MOL solver linking moving-boundary shell diffusion, external microsite urease kinetics, pH buffering, parameterised volumetric contraction or anionic Donnan swelling, and competing diffusivity constitutive laws (Lustig–Peppas with Nielsen tortuosity, Ogston obstruction, and simple steric exponential).
- `src/empirical_fits.py` Nonlinear least-squares benchmarking against Korsmeyer–Peppas and Higuchi empirical kinetics across the 5–60% release window.
- `src/sobol_gsa.py` Variance-based Saltelli/Jansen Sobol global sensitivity analysis (6-parameter and 7-parameter designs) using `scipy.stats.sobol_indices`.
- `src/boron_mass_balance.py` Seasonal elemental boron stoichiometry (borax decahydrate versus anhydrous borax), IRRI flooded-rice safety thresholds, 10-year zero-leaching accumulation, and single-granule microsite boric-acid urease-inhibition ratios.
- `run_all.py` Master script reproducing all CSV output tables in `results/` and all 300-DPI PNG and vector SVG figures in `figures/` and `submission_files/figures/`.
- `tests/test_model.py` Automated verification tests for thermodynamic accuracy, spherical geometry conservation, global mass balance (`< 1e-8%`), grid convergence (`N = 10, 20, 40, 80`), and constitutive directionality.

## Installation

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

## Verification and Reproducing All Results

Run the automated test suite:

```bash
pytest -v
```

Reproduce all simulation tables and 300-DPI figures:

```bash
python3 run_all.py
```

All generated CSV tables are written to `results/` and all publication figures are written to `figures/` and `submission_files/figures/`.

## License

Source code is released under the MIT License (`LICENSE`). Derived simulation datasets and documentation are released under CC BY 4.0.
