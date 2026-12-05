# 1D Rebar, Structural Steel & Pipe Cutting Stock Optimizer (Metric 12.0m / 11.7m / 6.0m)

Reduce reinforcement steel, structural section, aluminum extrusion, and pipe cutting waste from **8–14%** down to **< 1.5%** — outputting a shop-floor ready **Live-Formula Excel Cut-List** and **Visual Bar Cutting Diagram**.

Designed for **Structural Contractors, Steel Detailers, Rebar Fabricators, and Quantity Surveyors** across Australia (`AS/NZS 4671`), the UK (`BS 8666`), Singapore (`SS 560`), and global Metric markets.

> **Try Online Free (No Install):** [Free 1D Rebar Cutting Optimizer Web Tool](https://dat53xd9-arch.github.io/aec-engineering-calculators/#rebar-optimizer)
> **Want Unlimited Rows + Zero-Python Offline App + Metric & US Imperial (`20ft/40ft`, `#3–#11`) + Printable A4 Shop-Floor Cut Cards?** → [**Get PRO v1.1 Instant Download ($29)**](https://buy.polar.sh/polar_cl_R9cUEoqqpzDx6vg0GOeUJP4K2YyHy3eW3Eg702BjrG8) | [**3x Metric BOQ Master Kit PRO ($39)**](https://buy.polar.sh/polar_cl_WTo3gTam2fqsdGnq2nmJWfJv5EwnTXUTJchGx1ugh0l)

---

## Visual Output Preview

![Optimized 1D Rebar Cutting Plan](sample_output/sample_cut_plan_summary.png)

---

## Key Capabilities

- **3-Tier Auto-Solver Engine:** Automatically uses **Google OR-Tools (`CBC MILP`)** or **SciPy (`HiGHS Exact MILP`)** when installed, with a built-in **Zero-Dependency Pure-Python Pattern-Gen + Best-Fit** solver that runs cleanly on any Python `3.9–3.15` machine.
- **Shop-Floor Parameters Built In:** Configurable stock length (`12,000 mm`, `11,700 mm`, `6,000 mm`), saw blade kerf (`5 mm`), and reusable offcut threshold (`>= 1,000 mm`).
- **Live-Formula Excel Dashboard:** Side-by-side comparison of **Naive Single-Mark Cutting vs. Cross-Member Optimized Nesting**, with editable Steel Price (`USD/tonne`) dynamically updating total project dollar savings.
- **Zero Proprietary CAD License Needed:** Runs locally from standard CSV/Excel Bar Bending Schedules.

---

## Quick Start

```bash
pip install -r requirements.txt

# 1. Generate synthetic Metric 12.0m Bar Bending Schedule (N12, N16, N20, N25)
python generate_sample_bbs.py

# 2. Optimize cutting patterns + export Excel Cut-List & 300-DPI Visual PNG
python rebar_1d_optimizer.py \
  --input sample_output/sample_bar_schedule_input.csv \
  --out-xlsx sample_output/sample_optimized_cut_list.xlsx \
  --out-png sample_output/sample_cut_plan_summary.png \
  --stock-mm 12000 \
  --kerf-mm 5 \
  --steel-price 950
```

---

## Excel Workbook Structure (3 Print-Ready A4 Sheets)

1. **`01_Savings_Dashboard`** — Executive KPIs, diameter-by-diameter `SUMIFS` comparison (`Naive` vs `Optimized`), editable unit steel price cell, and native Excel Waste `%` comparison chart.
2. **`02_Optimized_Cut_Patterns`** — Exact shop-floor cutting instructions (`Pattern ID`, `Stock Bars Needed`, `Cutting Sequence`, `Offcut mm`, `REUSABLE / SCRAP` tag, `Utilization %`).
3. **`03_Input_Bar_Schedule`** — Complete input Bar Bending Schedule with live weight formulas (`d^2 / 162.2 kg/m`).

---

## Need Custom Integration?

Available for custom **Excel/CSV/DXF-to-Cut-List** pipelines, multi-stock-length optimization (combining `6m + 9m + 12m` + warehouse remnants), coupler/lap splice rules, or batch shop-drawing automation.

## License

MIT License — sample schedule is 100% synthetic.
