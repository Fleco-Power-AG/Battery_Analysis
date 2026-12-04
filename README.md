# Battery Analysis Toolchain (Fleco Power AG)

Economic analysis of battery storage systems (stand-alone, with PV and/or load). The toolchain
optimises one year of battery operation in 15-minute steps (oemof.solph / Pyomo / CBC), runs a
sizing sweep over battery sizes and C-rates, and creates a customer report in the Fleco layout,
in **German or French**.

## Folder structure

| Folder | Content |
| --- | --- |
| main folder | `run_alles.bat`, `run_battery_analysis.bat`, `run_battery_sizing.bat`, `.gitignore`, `README.md` |
| `01 Durchgeführte Analysen` | one folder per project (`YYYY-MM Name`) with `Inputs_<Name>.xlsx`, `kunde_<Name>.json`, `Output\` (not on GitHub) |
| `02 Vorlagen` | 5 input templates (English), `kunde_vorlage.json` (English) |
| `03 Stammdaten` | SwissIX CSV, `Solar_RMP.xlsx`, `out_secondary_up/down.csv`, `MeteoSwiss\` cache (in `.gitignore`) |
| `05 Code` | all Python modules, `assets\` (logo, illustration) |
| `06 Setup` | `setup.bat`, `environment.yml`, `conda_aktivieren.bat` |

## Quick start

1. Run `06 Setup\setup.bat` once (creates the conda environment `batterieanalyse`).
2. Double-click `run_alles.bat`.
   - **[1] Create a new project**: enter a project name, choose an input template. The project folder
     is created, the customer JSON and the inputs file open for editing. Save, close Excel and press a key.
   - **[2] Run an existing inputs file**: drag the `Inputs_<Name>.xlsx` into the window.
   - Alternatively drag `Inputs_<Name>.xlsx` directly onto `run_alles.bat`.
3. Choose the **report language**: `D` = German, `F` = French.
4. Choose whether to recalculate the battery analysis and the sizing sweep.
5. The customer report opens at the end. Open points from the plausibility checks are listed in the console
   and in `Kundenbericht_<Name>[_FR]_QA.txt`.

## Outputs (project folder)

| File | Content |
| --- | --- |
| `Kundenbericht_<Name>.pdf` | customer report in German |
| `Kundenbericht_<Name>_FR.pdf` | customer report in French |
| `Kundenbericht_<Name>[_FR]_QA.txt` | internal plausibility checks (German) |
| `Output\Bericht_<Name>.pdf` | technical report (German, internal; input for the customer report) |
| `Output\Sweep_<Name>.pdf / .xlsx` | sizing sweep with heatmaps |
| `Output\Ergebnis_<Name>.xlsx` | time series and revenue modules |
| `Output\konsole_<Name>.log` | full console and solver log |

Full console output instead of the compact view: `set BATTERIE_KONSOLE=voll` before starting.

## Input file (sheet `Parameters`)

The templates are in English. Older German input files keep working: labels, dropdown values and sheet
names are recognised in both languages (`parameter_layout.py`).

| Rows | Content |
| --- | --- |
| 2–3 | analysis period |
| 4–13 | energy tariff: tariff scheme (`SPOT`, `HT_NT`, `Time_Series`), HT/NT energy prices only (no grid fees), HT days/times, spot markup/discount |
| 14–19 | grid usage & levies HT/NT, storage grid fee (`none` / `refund` / `exempt`, Art. 14a StromVG), refund tariff HT/NT |
| 20–28 | feed-in PV and battery: scheme (`Spot`, `Fixed_Tariff`, `RMP`, `RMP_Floor`), GO, floor, fixed tariff |
| 30–33 | PV: DC power, production input (`Measured_Profile` / `Standard_Profile` / `Site_Profile`), curtailment at negative prices |
| 34–47 | battery: capacity, power, efficiencies, investment cost per kWh, maintenance, lifetime, cycles, SOC limits, **net cost** (fixed investment) |
| 48–52 | grid limits of site and battery (5'000 kW = no limit) |
| 54–58 | SRL (secondary control): participation, prices (`Market` / `Customer`), energy share, customer factor |
| 59–60 | load profile `Yes` / `No` (time series column I, kWh per quarter hour) |
| 62–77 | PV site: postcode, up to 4 arrays (kWp, tilt, azimuth), system losses, inverter AC power |

PV profile priority: measured profile in `Time_Series` column F > site profile (MeteoSwiss) > standard profile.

## Customer JSON (`kunde_<Name>.json`)

```json
{
  "customer": {"company": "...", "contact_person": "...", "address": ["...", "..."]},
  "project": {"name": "...", "site": "..."},
  "report_date": "DD.MM.YYYY",
  "contact": {"name": "Beat Faas", "function": "...", "phone": "...", "email": "..."}
}
```

Optional fields: `report_language` (`DE`/`FR`, used when the report is created without `--lang`),
`investment_chf`, `target_return_pct`, `max_power_kw`, `sensitivity_range_pct` (e.g. `[-50, 50]`),
`sensitivity_scenarios_pct`, `monthly_peaks_without_kw` / `monthly_peaks_with_kw` (12 values),
`texts: {"conclusion": "...", "not_assessed": "..."}`. Template placeholders that are not filled in
are left out of the report and flagged in the QA file. German keys from older projects still work.

## Running the steps individually

```bat
python run_battery_analysis.py "C:\...\Inputs_Name.xlsx"
python battery_sizing.py "C:\...\Inputs_Name.xlsx" [--investition ohne-sweep|ableiten]
python fleco_kundenreport.py --bericht Output\Bericht_Name.pdf --sweep Output\Sweep_Name.pdf ^
       --kunde kunde_Name.json --out Kundenbericht_Name_FR.pdf --lang FR
```

## Git

Repository `Fleco-Power-AG/Battery_Analysis`, branches `dev` and `main`:

```bat
git switch dev
git add -A
git status
git commit -m "..."
git push
git push origin dev:main
```
