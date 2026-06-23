# DTC Margin Teardown + 13-Week Cash — the 71% that's really 19% *(E2)*
**Muhammed A. Adediran · Quantitative Finance**
*Find the leak. Prove the number. Defend it.*

> A real, **formula-driven Excel model** (every figure is a live formula, not a typed number) plus a
> Python analytics layer that prints the headline numbers and renders the charts — so the result is
> verifiable with or without Excel. **Reproducible in one command: `python build_dtc_model.py`.**

---

## The bottom line

| | |
|---|---|
| Reported blended **gross margin** | **71.0%** |
| **True blended contribution margin** | **19.5%** |
| **Margin hiding** (returns, freight, fees, CAC) | **51.5 points** |
| **13-week cash trough** | **−$65k in Week 7** — the brand runs *out of cash* |

A founder looking at 71% feels safe. Gross margin only subtracts COGS — it says nothing about
returns, freight, payment fees, and the ad spend it took to acquire the order. Load those in and **51
points of margin disappear.**

![Margin teardown waterfall](./charts/margin_waterfall.png)

---

## Where the margin actually goes

The teardown is per-SKU, so the concentration is visible: the **Hero Serum carries the brand**, while
**Travel Mini, Accessory and New Launch run under 10% true contribution** once fully loaded — the
founder was subsidising launches with the hero product and couldn't see it on the P&L.

![True contribution by SKU](./charts/sku_contribution.png)

> **Decision it unlocks:** reprice or cut the three sub-10% SKUs (Travel Mini, Accessory, New Launch).
> The model quantifies exactly how much each is costing in loaded contribution.

---

## Profitable-on-paper ≠ safe-on-cash

The 13-week direct cash forecast is the half a P&L can't show. Two inventory POs land in **W3 and W7**,
and the second one drives ending cash to **−$65k** — a brand "growing nicely" that literally can't
fund its next production run. The model pinpoints the exact week and the **$155k peak drawdown**.

![13-week cash forecast](./charts/cash_forecast.png)

---

## Why it matters commercially

Two numbers a founder can act on the same day: *which SKUs to reprice or cut* (true contribution) and
*which week cash gets tight* (the 13-week trough). That's a complete financial diagnostic in a single
file — the leak found, the number proven, and the cash risk dated to the week.

---

## Run it yourself
```bash
python -m pip install -r requirements.txt
python build_dtc_model.py
```
Prints the headline numbers and writes the workbook, CSVs and charts.

## Artifacts
- `build_dtc_model.py` — the full build (formula-driven Excel + Python analytics + charts).
- `DTC-margin-13wk-cash.xlsx` — 3 sheets: SKU Margin · 13-Week Cash · Findings (all formula-linked).
- `summary.json` — the headline numbers; `sku_margin.csv` · `cash_forecast.csv` — the line detail.
- `charts/` — margin waterfall, true contribution by SKU, contribution dollars, 13-week cash curve.

*Data is anonymised/representative; the methodology is exactly what I run on a real brand's numbers.*
