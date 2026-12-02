# Who Gets the View?

[![DOI](https://zenodo.org/badge/DOI/10.5281/zenodo.24750404.svg)](https://doi.org/10.5281/zenodo.24750404)

**A data-driven analysis of daylight, nature views and quietness across room functions in residential interiors**

This repository contains the analysis code, the analysis sample and the full results for the article
*Who Gets the View? A Data-Driven Analysis of Daylight, Nature Views and Quietness Across Room Functions in
Residential Interiors*, submitted to the *International Journal of Arts, Architecture & Design* (JAARD).

The study uses simulation outputs from the open Swiss Dwellings dataset to compare visible greenery, visible
sky, daylight and night-time road traffic noise across living rooms, bedrooms/studies, kitchens and dining rooms
in 1,000 apartments (one per building). A single Python script performs every step, from downloading and
verifying the data to the statistical analyses, figures and tables.

**Version 2.0.2 (revision).** The analysis was extended in response to peer review: hierarchical (mixed) models
with random intercepts for sites and apartments, variance partitioning, bootstrap CIs that resample sites,
equivalence tests, window orientation and balcony doors derived from the plan geometry, alternative model
specifications and a wider set of robustness checks. Version 1.x reproduces the submitted analysis.
Version 2.0.1 added a validation of the window orientation against the simulated daylight; version 2.0.2 plots
view outcomes in units of 10⁻³ sr in Figures 2, 5 and 6 and aligns figure captions and sheet descriptions with
the numbering of the revised article. The numerical results are identical across versions 2.0.x.

The files in `results/` come from the full run of 2 December 2026 with script version 2.0.2 (default settings,
0 warnings; see `results/logs/run_log.txt`).

## Repository contents

| Path | Description |
|---|---|
| `jaard_analysis.py` | Complete analysis pipeline (data download, sampling, analyses, figures, tables) |
| `requirements.txt` | Python packages and the versions used for the published results |
| `results/` | Outputs of the run reported in the article (see below) |
| `results/data/sample_apartment_ids.csv` | Identifiers of the 1,000 sampled apartments |
| `results/data/analysis_sample_rooms.csv` | Room-level analysis sample with all variables |
| `results/tables/JAARD_results.xlsx` | All result tables; the README sheet describes each sheet |
| `results/tables/csv/` | The same tables as CSV files |
| `results/figures/` | Figures 1 to 7 and S1 to S4 (300 dpi PNG and vector PDF) and `figure_captions.txt` |
| `results/figures/floorplans/` | Exemplar floor plans and a floor-plan atlas of 24 sampled apartments |
| `results/results_summary.txt` | Key results in plain text |
| `results/logs/run_log.txt` | Log of the run, including package versions |
| `results/README.txt` | Short description of the output folder written by the script |
| `CITATION.cff`, `.zenodo.json` | Citation and archiving metadata |

## Data

Standfest, M., Franzen, M., Schröder, Y., Gonzalez Medina, L., Villanueva Hernandez, Y., Buck, J. H., Tan, Y.-L.,
Niedzwiecka, M., & Colmegna, R. (2022). *Swiss Dwellings: A large dataset of apartment models including aggregated
geolocation-based simulation results covering viewshed, natural light, traffic noise, centrality and geometric
analysis* (Version 3.0.0) [Data set]. Zenodo. https://doi.org/10.5281/zenodo.7788422

The dataset is licensed under CC BY 4.0. It is not included in this repository; the script downloads it
(about 932 MB) and checks its MD5 checksum. The files in `results/data/` are derived from the dataset and are
shared under the same licence.

## Requirements

Python 3.10 or later. Install the packages with

```
pip install -r requirements.txt
```

The statistical models (mixed models, cluster-robust regression, fractional logit, median regression) are
implemented with NumPy and SciPy. statsmodels is optional: when it is installed, the mixed model and the
cluster-robust OLS are cross-checked against it and the comparison is written to the log and to the
`Statsmodels_crosscheck` sheet.

The published results were produced with Python 3.10.6, NumPy 1.26.2, pandas 2.3.3, SciPy 1.15.3,
Matplotlib 3.10.9, openpyxl 3.1.5 and statsmodels 0.15.0 (cross-check only) on Windows 10. No GPU is needed. The extracted data need several GB of disk space.

## Running the analysis

```
python jaard_analysis.py --quick     (a fast check on 200 apartments; outputs are marked _quick)
python jaard_analysis.py             (the full analysis)
```

The script downloads the data to the folder that contains it (or to `--workdir`), extracts `geometries.csv` and
`simulations.csv` to `swiss_dwellings_raw/` and writes all outputs to a new folder `JAARD_outputs_<date_time>/`,
together with a ZIP archive of that folder. Later runs reuse the downloaded and extracted files. Reading the
data and the plan geometry takes most of the time.

Options (`python jaard_analysis.py --help`):

| Option | Default | Meaning |
|---|---|---|
| `--n` | 1000 | Number of apartments in the sample (0 = one from every eligible building) |
| `--seed` | 42 | Seed of the main sample |
| `--seed2` | 2026 | Seed of the second (robustness) sample |
| `--boot` | 2000 | Bootstrap resamples (sites are resampled) |
| `--boot-qr` | 200 | Bootstrap resamples for the median regression |
| `--atlas` | 24 | Apartments in the floor-plan atlas |
| `--quick` | | Fast check with a small sample and few resamples |
| `--skip-geometry` | | Do not derive window orientation from the plan geometry |
| `--no-crosscheck` | | Do not cross-check the models against statsmodels |
| `--workdir` | script folder | Folder for data and outputs |
| `--zip` | | Path to a manually downloaded `swiss-dwellings-v3.0.0.zip` |
| `--no-md5` | | Skip the MD5 check |
| `--install` | | Install missing packages with pip |
| `--csv-semicolon` | | Write CSV files with `;` separator and `,` decimal mark |
| `--no-open` | | Do not open the output folder at the end (Windows) |

With the default settings and the package versions above, the script reproduces the results in `results/`
exactly. The main sample is identical to that of version 1.

## Correspondence with the article

| Article | File in `results/` |
|---|---|
| Figure 1 | `figures/Fig1_workflow` |
| Figure 2 | `figures/Fig2_room_function_distributions` |
| Figure 3 | `figures/Fig3_living_vs_bedroom_paired` |
| Figure 4 | `figures/Fig4_example_floor_plans` |
| Figure 5 | `figures/Fig5_regression_coefficients` |
| Figure 6 | `figures/Fig6_bedroom_quiet_view_quadrants` |
| Figure 7 | `figures/Fig7_variance_partition` |
| Figures S1 to S4 | `figures/FigS1_spearman_correlations`, `FigS2_model_diagnostics`, `FigS3_daylight_by_time`, `FigS4_window_orientation` |
| Table 4 | Sheets `Sample_characteristics`, `Sample_room_types` |
| Table 5 | Sheets `RQ1_Descriptives`, `RQ1_MixedModel` and `Variance_partition` (contrasts in `RQ1_Contrasts`) |
| Table 6 | Sheets `RQ2_Paired` and `RQ2_Equivalence` |
| Table 7 | Sheets `RQ3_Models` (model `D_LMM_extended`) and `RQ3_Model_fit` |
| Table 8 | Sheet `Sensitivity_rrb` |
| Tables S1, S2 | Sheets `Variables`, `Column_map`, `Room_type_mapping` |
| Table S3 | Sheet `Representativeness` |
| Table S4 | Sheets `Geometry_check`, `Orientation_validation`, `Orientation_rotation_scan`, `Opening_types` |
| Table S5 | Sheets `RQ1_MixedModel`, `RQ1_MixedModel_rank`, `RQ1_KruskalWallis` (Dunn tests in `RQ1_Dunn`) |
| Table S6 | Sheets `RQ2_Paired`, `RQ2_Room_attributes` |
| Tables S7, S8 | Sheets `RQ3_Models`, `RQ3_Model_fit` (models A to I) |
| Table S9 | Sheets `RQ3_Diagnostics`, `RQ3_VIF` |
| Table S10 | Sheets `RQ4_Spearman`, `RQ4_Partial_Spearman`, `RQ4_Independence`, `RQ4_Tertiles`, `RQ4_Quadrants`, `RQ4_Quadrant_tests` |
| Table S11 | Sheet `Daylight_by_time` |
| Table S12 | Sheets `Sensitivity`, `Sensitivity_rrb` |
| Table S13 | Sheet `Test_families` |
| Closeness validation (Section 4.4) | Sheets `Closeness_validation`, `Closeness_by_room` |

View outcomes are stored in steradians (sr); the article reports them in units of 10⁻³ sr. Daylight is in
kilolux (klx) and noise in dB(A).

## Method in brief

* Room functions: LIVING_ROOM and LIVING_DINING (living room), ROOM and BEDROOM (bedroom/study), KITCHEN and
  KITCHEN_DINING (kitchen), DINING (dining room). The mapping is saved in the `Room_type_mapping` sheet.
* Sample: apartments with at least one living room and one bedroom/study; one apartment drawn at random per
  building; 1,000 of these drawn at random (seed 42). Apartments are identified by site, building and apartment
  identifiers because apartment identifiers are unique only within a site.
* Plan geometry: each window and balcony door is matched to the room on one side of its wall; the outward normal
  gives its orientation (southness, eastness, number of aspects) and the other side shows whether it opens to the
  exterior or to a balcony or loggia. The plan coordinates are site-local, with +y pointing north as documented
  for the dataset; the orientation is validated against the simulated daylight at different times of day
  (sheet `Orientation_validation`). Building floors, top-floor position and buildings per site come from the
  same files.
* RQ1: linear mixed models (REML) with room function as fixed effect and random intercepts for sites and
  apartments; Wald tests (Holm), marginal and conditional R², variance partition and pairwise contrasts.
  Kruskal-Wallis and Dunn tests are reported as descriptive statistics.
* RQ2: Wilcoxon signed-rank tests of living room versus bedroom/study within apartments, matched-pairs
  rank-biserial correlation, probability of superiority, bootstrap CIs that resample sites, and equivalence tests
  against smallest effects of interest (3 dB(A) for noise, 0.05 for greenery share, 0.10 klx for daylight).
* RQ3: mixed models with base and extended predictors (orientation, multi-aspect windows, building configuration,
  visible roads); OLS with apartment- or site-clustered errors, median regression and fractional logit as checks;
  alternative depth and openness measures; diagnostics and VIF.
* RQ4: Spearman and partial Spearman correlations between night-time noise and view or daylight in
  bedrooms/studies with site-cluster bootstrap CIs; odds ratio and Cramér's V for median and tertile splits.
* Robustness: a second random sample (seed 2026), one apartment from every eligible building, one apartment per
  site, single-floor apartments, room-label variants, alternative view statistics and daylight at every
  simulated time step.

## Citation

If you use this code or the derived data, please cite the article, this archived version and the dataset:

Bal, H., Koyuncu, F., & Polat, A. I. (2026). Who gets the view? A data-driven analysis of daylight, nature views
and quietness across room functions in residential interiors. *International Journal of Arts, Architecture &
Design*. [DOI]

Bal, H., Koyuncu, F., & Polat, A. I. (2026). *Who gets the view? Analysis code and results* (Version 2.0.2)
[Computer software]. Zenodo. https://doi.org/10.5281/zenodo.24750405

Each release of this repository is archived on Zenodo. The DOI 10.5281/zenodo.24750405 identifies version 2.0.2,
the version used in the article; the concept DOI 10.5281/zenodo.24750404 always resolves to the latest version.
`CITATION.cff` holds the citation metadata.

## Licence

The code is released under the MIT Licence (see `LICENSE`). The Swiss Dwellings data and the derived files in
`results/data/` are licensed under CC BY 4.0.
