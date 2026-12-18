# Electric Vehicle Charging Infrastructure Requirements for Nigeria to 2060: model, data and code

Code and data for the paper *Electric Vehicle Charging Infrastructure Requirements for Nigeria to 2060*
(*Utilities Policy*). The supplementary Excel workbook, the Monte Carlo analysis and every
figure in the paper can be regenerated from this repository.

## What is here

| Path | Contents |
|---|---|
| `code/build_workbook.py` | Rebuilds the supplementary workbook from scratch. **Every formula in the workbook is written here**; labels and input values come from `code/workbook_static.py`, the GDP/population series from `raw_data/macro_inputs_NGA.csv`, the parameter provenance table from `raw_data/parameter_dictionary.csv`, and formatting from `raw_data/workbook_format.json`. |
| `code/verify_workbook.py` | Compares the rebuilt workbook with the authoritative file cell by cell (values, formulas, number formats, fonts, fills, merged cells, column widths, row heights). Expected result: `differences: 0`. |
| `code/validate_model.py` | Independent re-implementation of the whole model in Python; recomputes 3,009 cells from the inputs (including the year-specific load factor, the anchored Scenario B asymptote and the throughput-constrained sensitivity) and compares them with the workbook. Expected result: `Failures: 0`. |
| `code/monte_carlo.py` | The surrogate Monte Carlo analysis of Section 4.6 (5,000 draws, seed 42). Writes `outputs/monte_carlo_draws.csv` and `outputs/monte_carlo_summary.csv`. |
| `code/figures/fig01_…py` – `fig11_…py` | One standalone script per figure in the paper; `common.py` holds the shared workbook access. |
| `code/data_vintage_sensitivity.py`, `code/Gompertz_Fit.py` | Sensitivity of the central case to GDP/population data vintage; nonlinear cross-check of the Gompertz fit. |
| `code/income_growth_sensitivity.py` | Scenario B 2060 with a different real GDP-per-capita growth rate (default 1.3%/yr): copies and recalculates the workbook with LibreOffice; the master is not modified. |
| `raw_data/` | Input extracts with sources and retrieval dates; the authoritative workbook used for verification. |
| `workbook/` | The rebuilt (and recalculated) supplementary workbook. |
| `figures/` | Figures 1–11 (PNG 300 dpi and SVG), identical to the figures embedded in the manuscript. |
| `CITATION.cff`, `SHA256SUMS.txt` | Citation metadata; SHA-256 checksums of every tracked file in this version of the repository. |

## Reproduce everything

```bash
python3 -m pip install -r requirements.txt      # exact versions used: requirements-lock.txt
bash code/run_all.sh
```

`run_all.sh` rebuilds the workbook, verifies it against `raw_data/authoritative_workbook_R2.xlsx`, recalculates it with
LibreOffice, runs the independent validator and the Monte Carlo analysis, and regenerates all figures. Without
LibreOffice, open and save the rebuilt workbook in Excel (so formulas evaluate), then run the remaining scripts directly:

```bash
python3 code/validate_model.py workbook/Nigeria_EV_Charging_Master_R2.xlsx
python3 code/monte_carlo.py    workbook/Nigeria_EV_Charging_Master_R2.xlsx
python3 code/figures/fig04_annual_twh.py          # or any other figure
```

## The model in brief

Vehicle stock is projected 2010–2060 from three anchors (one estimated: the World Bank 2010 base year; two observed: NBS 2017 and 2018 counts) with an anchor-derived 2010-2018 growth rate used to bridge to 2024, under three
scenarios: **A** constant growth at the World Bank (2013) implied rate (high-growth scenario), **B** a Gompertz
motorisation model driven by real income and population, fitted to the anchors and scaled to the common 2024 fleet
(central case; anchoring the fitted curve to the bridged 2024 fleet multiplies it by 1.23, so its effective asymptote is about
368 vehicles per 1,000 rather than the nominal γ = 300), **C** growth declining to population growth plus income elasticity ×
GDP-per-capita growth (low-growth scenario). The managed-charging load factor is computed for each year from that year's charging mix. Class-specific logistic EV-adoption curves, vehicle-kilometres, energy intensities and charger ratios give
annual charging electricity, charger and battery-swap counts, uncontrolled peak load, the gross managed EV peak (managed at-wall
peak × a 1.20 delivery allowance; an assumed multiplier, not a firm-capacity estimate) and net first-installation capital. `Assumptions!B92 = 1` forces every class to 100% EV stock share in 2060 (the complete-electrification variant).

Row/column positions used by the scripts are listed at the top of `code/build_workbook.py`.

## Data sources

Vehicle stock: National Bureau of Statistics (Nigeria) Road Transport Data; Cervigni et al. (2013), World Bank.
GDP: World Bank WDI, GDP in constant 2015 US$ (`NY.GDP.MKTP.KD`). Population: UN World Population Prospects 2024
(1 January). Charging parameters: see `raw_data/parameter_dictionary.csv` (75 inputs with value, unit, source, locator
and type). Source data remain subject to their publishers' terms; the code in this repository is released under the MIT
licence.

## Change log

**17 December 2026 (R2.7).** Figure 3 only; no model or value changes. The calibration-target line and its ETP note, and
the legend title, are removed from Figure 3 (`code/figures/fig03_ev_scurves.py`); the legend still gives rounded t50 and
k values (exact values in `Assumptions` B16:C21). The regenerated `figures/fig3_ev_scurves.png` is the figure submitted
with the article.

**16 December 2026 (R2.5).** Wording only; no value changes. Scenarios A and C are labelled high-growth and low-growth
scenarios rather than upper and lower bounds (Figure 4 legend, `Fleet projections` A2/C17/E17, `Validation` A2/A17/A19, README);
`Validation` A2 note corrected to ~15.3 M vehicles in 2018 (matching D9). Notes `Assumptions` A58, A59, C53, C64, C65 and
`Sensitivity` A158, H100 reworded (gross managed EV peak terminology; no unsupported "conservative" claims).

**16 December 2026 (R2.4).** Documentation and source-note corrections from a further audit pass; no model result changes
(verify 0 differences, validator 3,009 checks / 0 failures, Monte Carlo unchanged).
* `Validation` A7:A8: the intermediate NBS estimates (Q3 2017, Q1 2018) are placed on the model's time axis proportionally
  between the Q1 2017 and Q4 2018 anchors (2/7 and 4/7), so the four quarterly points are in chronological order; comparators
  D7:F8 re-interpolated; note in G7. Figure 1 uses the same positions.
* Figure 3 legend states that t50 and k are rounded (exact values in `Assumptions` B16:C21).
* `Assumptions` notes: F6, F8, F9, F11 (VKT sources are Cervigni et al. 2013 Table 21.5; unsupported light-freight link
  removed; coach intensity labelled as an assumed value), C55 (within-category diversity, before the 0.90 factor), C88 (B6
  depends on D6), C89 (tricycle value is a commercial-duty proxy), C92 (rescaling changes the 50% crossing year), F47
  (income growth not varied in the one-at-a-time analysis; see below).
* `raw_data/parameter_dictionary.csv`: energy intensities described as battery-side, author-selected values; diversity
  factors as within-category shares; depot ratio as transferred from the ICCT light-duty treatment (2 or 3 vehicles per
  port gives USD 489.6 / 374.9 bn); gamma comparators corrected (Dargay earlier specification; Wu et al. 2014).
* New `code/income_growth_sensitivity.py`: 1.3%/yr real GDP-per-capita growth gives 60.3 M vehicles, 325 TWh and USD 243.9
  bn in Scenario B 2060 (reported in Section 4.6).

**16 December 2026 (R2.3).** Mix-consistent load factors for the sensitivity cases, and terminology; central case, tables
and Monte Carlo unchanged.
* `Sensitivity` rows 163–206: for each activity/technology case (central; private-car VKT 17,000 km; full Table 21.6 set;
  HGV share 20%; HGV share 95%) the class energies are mapped to the five charging segments exactly as in `Load profile`
  row 30, the hourly profiles are re-weighted and the load factor recomputed. Gross managed EV peak: 126.3 (central),
  107.9, 108.4, 73.8 and 141.0 GW. Rows 156 and 160 keep the fixed-baseline-LF values (96.5 / 97.8 / 89.4 GW) and are
  labelled as comparisons only; row 161 links to the mix-consistent values.
* `Assumptions!B57`: the 60% public-AC / 40% DC-fast split of non-home car/LCV energy is now a single named input, referenced
  from `Load profile` (row 30, J46:AS47), `Delivery check` column F and the new block; previously a literal 0.6/0.4.
* Labels: "Dispatched generation, smart" → "Gross managed EV peak incl. 20% delivery allowance" (Results column U, Summary
  2060 row 8, Figure 6); `Assumptions!C59` note reworded.
* `validate_model.py`: 3,009 checks, 0 failures. Figure scripts pin the DejaVu Sans font so that regenerated figures match the
  manuscript; Figure 9 regenerated at 300 dpi.
* Stale duplicates of `build_workbook.py`, `workbook_format.json` and the two workbook copies at the repository root (left from
  the initial upload and never updated) removed; the code and workbook live only under `code/`, `raw_data/` and `workbook/`.
* `raw_data/parameter_dictionary.csv`: VKT rows describe the class values as author-selected (simple means given); the grid-upgrade
  row describes USD 450/kW as an independent screening assumption; the swap-ratio and charger-CAPEX rows cite sources that are
  in the article's reference list (no dangling "Spiro, 2025" / "Nicholas (2019)").

**16 December 2026 (R2.2).** Two one-way sensitivities added to the `Sensitivity` sheet, both prompted by an independent audit;
central case, tables and Monte Carlo unchanged.
* Rows 116–117: HGV battery-electric share in 2060 (20% = ETP 2.0 update hydrogen-dominated heavy trucking; 95% = parity with
  light-duty classes; central 80%). Now the largest bar in Figure 10 (−USD 200.0 bn / +USD 49.9 bn).
* Rows 145–160: vehicle-activity sensitivity on energy — private-car VKT 17,000 km/yr (Cervigni et al. 2013, Table 21.6
  bias-adjusted value) and the full Table 21.6 activity set; at-wall demand 428 / 434 TWh vs 560 TWh central; plus the energy
  effect of the 20% HGV case (397 TWh). Charger counts and CAPEX unchanged by construction.
* `validate_model.py` reproduces all new cells (2,843 checks, 0 failures); `common.py` adds row 116 to the tornado.


**15 December 2026 (second revision, R2.1).** Workbook and code updated together; no headline result changes.
* `Delivery check`: battery-swap deliverable energy is now expressed on the at-wall basis (× `Assumptions!B61`), making it
  comparable with assigned at-wall energy (Scenario B swap headroom 5.22 → 5.69); a class-level private-car Level 1 socket
  check is added in rows 34–41.
* `Load profile`: columns D and F normalised so each sums to exactly 1 (managed-generation values move by < 0.003%).
* `Sensitivity`: the two t₅₀ rows are ordered −5 yr then +5 yr like every other perturbation; Figure 10 colours follow.
* `Validation`: quarter-dated NBS anchors (Q3 2017, Q1 2018) are compared with interpolated model values.
* Documentation cells: GDP indicator link (`Assumptions!F46`), composition note (10.5 cars per bus), provenance locators,
  VKT provenance labels; `code/figures/fig04_annual_twh.py` labels the 36 TWh benchmark as 2024 grid injection.
* `raw_data/authoritative_workbook_R2.xlsx` and `raw_data/workbook_format.json` regenerated; `validate_model.py` follows the
  swap and t₅₀ changes (2,830 checks, 0 failures).
