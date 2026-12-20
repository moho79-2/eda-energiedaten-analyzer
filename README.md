# EDA Energiedaten Analyzer

Analyze Excel energy reports exported from the Austrian EDA Portal. The script
summarizes consumption and generation per **Zählpunkt**, joins points to house
and apartment labels, compares the report's dynamic allocation with a simple
static allocation scenario, and exports semicolon-separated CSV files.

The tool works locally with exported files. It does not connect to or modify the
EDA Portal.

## Requirements

- Python 3.10 or later
- `openpyxl`

Install the dependency:

```bash
python -m pip install openpyxl
```

## Input files

### EDA report

The report workbook must contain these sheets:

- **Übersicht** — period totals per Zählpunkt, including the portal's dynamic
  allocation values.
- **Energiedaten** — quarter-hour readings used for interval summaries and the
  static allocation scenario.

### Zählpunkt-to-apartment mapping

Optionally place the mapping workbook at `./input/Zuordnung.xls`; if present,
the script loads it automatically. The first worksheet must have these columns
in its first row:

| Haus | Wohnung | Zählpunkt |
|---|---|---|
| 7 | 1 | 185869 |
| 7 | Erzeugung | AT… |

Both full Zählpunkt IDs and the numeric suffixes used in the mapping file are
supported. Apartment, common-area, and generation labels are included in the
output. Use `-z PATH` to specify another mapping workbook.

The mapping is optional. Without it, dynamic analysis still runs, but apartment
labels are blank and the house-based static allocation is unavailable (static
allocation columns are zero). The script prints a warning in that case.

## Run

Put one or more EDA `.xlsx` reports in `./input`, then run:

```bash
python analyze_zaehlpunkte.py
```

With no workbook argument, the script processes **all `.xlsx` files** in
`./input`. To process just one report:

```bash
python analyze_zaehlpunkte.py ./input/GC107122_2026-11-01T00_00-2026-11-30T23_45.xlsx
```

All generated CSVs are written to `./results`.

By default, prices are **30 cents/kWh for consumption** and **18 cents/kWh for
generation**. Override them in cents/kWh:

```bash
python analyze_zaehlpunkte.py \
  --consumption-price 30 \
  --generation-price 18
```

The only mapping/file option is `-z PATH`; prices can also be configured with
`--consumption-price` and `--generation-price`. Run
`python analyze_zaehlpunkte.py --help` for details.

## Output files

The script writes CSV files using semicolons as separators and UTF-8 with a BOM
for spreadsheet compatibility. Every output filename is prefixed with the
source workbook's first filename part and includes the report's start and end
dates in `YYYY-MM-DD` format. The persistent global overview is the exception:
it always uses `./results/gesamtuebersicht_global.csv` so reports accumulate in
one file. For example, a workbook beginning
`GC107122_...xlsx` produces
`results/GC107122_zaehlpunkt_analyse_2026-11-01_2026-11-30.csv`.

| File | Contents |
|---|---|
| `zaehlpunkt_analyse.csv` | Per-Zählpunkt report based on **Übersicht**, with the dynamic report figures, cost/credit calculations, static totals, and static-minus-dynamic differences. |
| `zaehlpunkt_analyse_lesbar.csv` | Per-consumption-point summary with house/apartment, allocated consumption, dynamic and static allocation/self-use, cost, savings, and the difference in savings. |
| `gesamtuebersicht_global.csv` | Persistent global totals for dynamic and static self-use savings, generation surplus (`Einspeisung`) income, and combined savings plus export income. Each source/report-interval pair gets one row; rerunning the same report replaces its existing row. |
| `energiedaten_intervalle_lesbar.csv` | Wide, human-readable quarter-hour table. Consumer points show consumption plus dynamic/static Anteil and Eigendeckung; generation points show generation, allocated generation, and surplus values. |
| `energiedaten_static_intervalle.csv` | Long-form interval-level static calculations, along with dynamic consumer values and generation readings. |
| `energiedaten_static_zaehlpunkt_analyse.csv` | Per-Zählpunkt summary from `Energiedaten`, combining dynamic interval sums and static totals with cost and difference columns. |
| `energiedaten_dynamic_abgleich.csv` | Reconciliation of selected dynamic interval sums against the totals in `Übersicht`. A `matches` value is true when the difference is below 0.000001 kWh. |

### Static allocation assumption

The static allocation is a **what-if scenario**, not an EDA Portal allocation
rule. For each house, the script divides that house's quarter-hour generation
equally among the unique Zählpunkt labels in the mapping file for that house:

```text
static Anteil per interval = house generation per interval / house Zählpunkt count
static Eigendeckung = min(static Anteil, measured consumption for that interval)
```

The count includes the house's generation point when it is present in the
mapping. If a house has no generation readings in `Energiedaten`, its static
allocation is zero. EDA's dynamic `Anteil` and `Eigendeckung` are kept separate
and are never replaced by these estimates.

### Cost calculations

- Consumption cost uses measured consumption from `Übersicht` at the configured
  consumption price.
- Dynamic/static self-use savings are their respective Eigendeckung kWh
  multiplied by the configured consumption price.
- For a mapped generation point, generation income uses its reported
  `Restüberschuss` at the configured generation price.

These are estimates based on the configured unit prices; they do not include
grid fees, taxes, or other contract-specific charges.

## Data and privacy

Source workbooks, mapping files, and generated CSVs are local inputs/outputs and
are ignored by Git. Do not commit real Zählpunkt IDs or household consumption
data unless you intentionally want to publish them.
