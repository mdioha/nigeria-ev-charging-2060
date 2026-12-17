#!/usr/bin/env python3
"""income_growth_sensitivity.py -- Scenario B 2060 under an alternative real GDP-per-capita growth rate.

Copies the recalculated master workbook, sets Assumptions!B47 (real GDP per capita growth, 2024-2060; central 2.5%/yr)
to the test value, recalculates the copy with LibreOffice and reports the 2060 Scenario B fleet, at-wall demand, gross
managed EV peak and net build-out CAPEX. Default test value: 1.3%/yr (IMF medium-term rate cited in the parameter
dictionary), which gives 60.3 million vehicles, 325 TWh and USD 243.9 bn (Section 4.6 of the paper).
The master workbook itself is not modified.
Usage: python3 code/income_growth_sensitivity.py [growth ...]   (requires soffice; writes outputs/income_growth_sensitivity.csv)
"""
import csv, shutil, subprocess, sys, tempfile
from pathlib import Path
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
WB = ROOT / 'workbook' / 'Nigeria_EV_Charging_Master_R2.xlsx'
rates = [float(x) for x in sys.argv[1:]] or [0.013]
rows = []
with tempfile.TemporaryDirectory() as tmp:
    tmp = Path(tmp)
    for g in [0.025] + rates:
        wb = load_workbook(WB); wb['Assumptions']['B47'] = g
        src = tmp / f'g{g}.xlsx'; wb.save(src); out = tmp / 'out'
        subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', str(out), str(src)], check=True, capture_output=True)
        r = load_workbook(out / src.name, data_only=True)['Results Scenario B']
        rows.append({'gdp_pc_growth': g, 'fleet_2060_M': r['B39'].value / 1e6, 'demand_2060_TWh': r['J39'].value,
                     'gross_managed_peak_2060_GW': r['U39'].value, 'capex_2060_USDbn': r['T39'].value})
        print(f"growth {g:.3f}: fleet {rows[-1]['fleet_2060_M']:.2f} M, {rows[-1]['demand_2060_TWh']:.2f} TWh, "
              f"{rows[-1]['gross_managed_peak_2060_GW']:.2f} GW, USD {rows[-1]['capex_2060_USDbn']:.2f} bn")
(ROOT / 'outputs').mkdir(exist_ok=True)
with open(ROOT / 'outputs' / 'income_growth_sensitivity.csv', 'w', newline='') as f:
    w = csv.DictWriter(f, fieldnames=list(rows[0])); w.writeheader(); w.writerows(rows)
