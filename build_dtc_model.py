"""
E2 PROOF PROJECT — DTC SKU-Margin Teardown + 13-Week Cash Model
Author: Muhammed A. Adediran

For an anonymised DTC brand (the SKU set shown), this builds:
  * A real, formula-driven Excel workbook (every figure is a live Excel formula):
        Sheet 1  SKU Margin   - gross margin LOOKS healthy; true contribution after returns,
                                freight, payment fees and CAC tells a very different story.
        Sheet 2  13-Week Cash - weekly direct cash forecast revealing a mid-quarter trough.
        Sheet 3  Findings     - the two numbers that change decisions.
  * A Python analytics layer that PRINTS the headline numbers (so they are verifiable without
    Excel), writes CSV outputs, and renders branded charts to ./charts/.

The same arithmetic drives the Excel formulas and the Python summary, so they always agree.
Run:  python build_dtc_model.py
"""
import os, json, csv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

OUT = os.path.dirname(os.path.abspath(__file__))
CHARTS = os.path.join(OUT, "charts"); os.makedirs(CHARTS, exist_ok=True)

NAVY, GOLD, RED, GREEN, GREY = "#1A2B4A", "#B08D57", "#C0392B", "#1E8449", "#9AA5B1"
plt.rcParams.update({"figure.dpi": 130, "font.size": 10, "axes.edgecolor": "#33415C",
                     "axes.titleweight": "bold", "axes.titlecolor": NAVY,
                     "figure.facecolor": "white", "axes.grid": True,
                     "grid.color": "#E6E9EF", "grid.linewidth": 0.8})
PMT_FEE = 0.029

# ---- source data: realistic SKUs (hero looks great, 'subsidy' SKUs quietly bleed) ----
# (name, units, price, unit_cogs, return_rate, freight/unit, CAC ad/unit)
skus = [
 ("Hero Serum",   14000, 48, 11.0, 0.06, 3.2,  9),
 ("Refill Pack",   9000, 22,  6.5, 0.04, 2.8,  7),
 ("Travel Mini",  11000, 16,  5.8, 0.09, 3.0, 11),
 ("Bundle Set",    4200, 92, 26.0, 0.11, 5.5, 16),
 ("Cleanser",      7600, 29,  9.4, 0.07, 3.1, 10),
 ("Limited Drop",  2600, 64, 18.0, 0.14, 4.8, 21),
 ("Accessory",     8800, 19,  7.2, 0.05, 2.9,  8),
 ("New Launch",    3300, 38, 13.5, 0.13, 3.6, 24),
]

# ============================ PYTHON ANALYTICS LAYER =========================
rowsP = []
for name, u, price, cogs, ret, frt, cac in skus:
    rev = u*price; cogs_d = u*cogs; returns = rev*ret; freight = u*frt
    fees = rev*PMT_FEE; ad = u*cac
    contrib = rev - cogs_d - returns - freight - fees - ad
    rowsP.append({"sku": name, "units": u, "revenue": rev, "cogs": cogs_d,
                  "returns": returns, "freight": freight, "fees": fees, "ad": ad,
                  "contribution": contrib, "gm_pct": (rev-cogs_d)/rev, "tc_pct": contrib/rev})
def col(k): return sum(r[k] for r in rowsP)
REV = col("revenue"); GP = REV - col("cogs")
GM = GP/REV; TC = col("contribution")/REV
waterfall = [("Gross margin", GM),
             ("Returns", -col("returns")/REV), ("Freight", -col("freight")/REV),
             ("Payment fees", -col("fees")/REV), ("CAC", -col("ad")/REV),
             ("True contribution", TC)]

# 13-week direct cash ($000s) — collections lumpy, two inventory POs land mid-quarter
weeks       = list(range(1, 14))
collections = [118,122,109,131,127,140,124,119,133,145,151,138,162]
inventory   = [0,0,180,0,0,0,210,0,0,0,0,0,0]
adspend     = [34,36,33,40,38,42,37,36,40,44,46,41,49]
payroll     = [28]*13
fixed       = [19]*13
other       = [6,7,5,8,6,9,6,6,7,8,8,7,9]
START = 90.0
ending, cash = [], START
for w in range(13):
    cash += collections[w]-inventory[w]-adspend[w]-payroll[w]-fixed[w]-other[w]
    ending.append(cash)
trough = min(ending); trough_wk = ending.index(trough)+1

# ============================ EXCEL (formula-driven) =========================
wb = Workbook()
hdr = Font(bold=True, color="FFFFFF"); hfill = PatternFill("solid", fgColor=NAVY[1:])
bold = Font(bold=True); money = '#,##0'; pct = '0.0%'; usd = '$#,##0'
def style_header(ws, row, ncol):
    for c in range(1, ncol+1):
        cell = ws.cell(row=row, column=c); cell.font = hdr; cell.fill = hfill
        cell.alignment = Alignment(horizontal="center")

ws = wb.active; ws.title = "SKU Margin"
ws["A1"] = "SKU-Level Margin Teardown — true contribution vs the gross margin you report"
ws["A1"].font = Font(bold=True, size=13, color=NAVY[1:])
cols = ["SKU","Units","Price","Unit COGS","Return %","Freight/unit","CAC (ad/unit)","Revenue",
        "COGS","Returns cost","Freight","Pmt fees (2.9%)","Ad spend","Contribution",
        "Gross Margin %","TRUE Contribution %"]
ws.append([]); ws.append(cols); style_header(ws, 3, len(cols))
r = 4
for name,u,price,cogs,ret,frt,cac in skus:
    ws.cell(r,1,name); ws.cell(r,2,u); ws.cell(r,3,price); ws.cell(r,4,cogs)
    ws.cell(r,5,ret); ws.cell(r,6,frt); ws.cell(r,7,cac)
    ws.cell(r,8, f"=B{r}*C{r}"); ws.cell(r,9, f"=B{r}*D{r}"); ws.cell(r,10,f"=H{r}*E{r}")
    ws.cell(r,11,f"=B{r}*F{r}"); ws.cell(r,12,f"=H{r}*{PMT_FEE}"); ws.cell(r,13,f"=B{r}*G{r}")
    ws.cell(r,14,f"=H{r}-I{r}-J{r}-K{r}-L{r}-M{r}")
    ws.cell(r,15,f"=(H{r}-I{r})/H{r}"); ws.cell(r,16,f"=N{r}/H{r}")
    for cc in (3,4,6,7,8,9,10,11,12,13,14): ws.cell(r,cc).number_format = usd
    ws.cell(r,5).number_format = pct; ws.cell(r,15).number_format=pct; ws.cell(r,16).number_format=pct
    r += 1
tot = r
ws.cell(tot,1,"TOTAL / BLENDED").font = bold
for cc in (8,9,10,11,12,13,14):
    ws.cell(tot,cc, f"=SUM({get_column_letter(cc)}4:{get_column_letter(cc)}{r-1})")
    ws.cell(tot,cc).number_format = usd; ws.cell(tot,cc).font = bold
ws.cell(tot,15, f"=(H{tot}-I{tot})/H{tot}"); ws.cell(tot,15).number_format=pct; ws.cell(tot,15).font=bold
ws.cell(tot,16, f"=N{tot}/H{tot}"); ws.cell(tot,16).number_format=pct; ws.cell(tot,16).font=bold
ws.column_dimensions["A"].width = 16
for c in range(2,17): ws.column_dimensions[get_column_letter(c)].width = 12

cs = wb.create_sheet("13-Week Cash")
cs["A1"] = "13-Week Direct Cash Forecast — the question your P&L can't answer"
cs["A1"].font = Font(bold=True, size=13, color=NAVY[1:])
wk = [f"W{i}" for i in weeks]
cs.append([]); cs.append(["($000s)"]+wk); style_header(cs,3,14)
rows = [("Starting cash",None),("+ Collections",collections),("- Inventory POs",inventory),
        ("- Ad spend",adspend),("- Payroll",payroll),("- Fixed (rent/SaaS/etc)",fixed),
        ("- Other",other),("Net cash flow",None),("ENDING CASH",None)]
rr = 4; labelrow = {}
for label,_ in rows: labelrow[label]=rr; cs.cell(rr,1,label); rr+=1
for label,series in rows:
    if series is None: continue
    for w in range(13): cs.cell(labelrow[label], 2+w, series[w]).number_format = money
sr=labelrow["Starting cash"]; er=labelrow["ENDING CASH"]; nr=labelrow["Net cash flow"]
for w in range(13):
    c = get_column_letter(2+w)
    if w==0: cs.cell(sr,2, START)
    else: cs.cell(sr,2+w, f"={get_column_letter(1+w)}{er}")
    cs.cell(sr,2+w).number_format = money
    cs.cell(nr,2+w, f"={c}{labelrow['+ Collections']}-{c}{labelrow['- Inventory POs']}-{c}{labelrow['- Ad spend']}-{c}{labelrow['- Payroll']}-{c}{labelrow['- Fixed (rent/SaaS/etc)']}-{c}{labelrow['- Other']}")
    cs.cell(nr,2+w).number_format = money
    cs.cell(er,2+w, f"={c}{sr}+{c}{nr}"); cs.cell(er,2+w).number_format=money; cs.cell(er,2+w).font=bold
for lbl in ("Starting cash","Net cash flow","ENDING CASH"): cs.cell(labelrow[lbl],1).font=bold
cs.column_dimensions["A"].width = 24
for c in range(2,15): cs.column_dimensions[get_column_letter(c)].width = 8

fs = wb.create_sheet("Findings")
fs["A1"]="The two numbers that change decisions"; fs["A1"].font=Font(bold=True,size=14,color=NAVY[1:])
fs["A3"]="1. Reported (blended) gross margin"; fs["B3"]=f"='SKU Margin'!O{tot}"; fs["B3"].number_format=pct
fs["A4"]="   TRUE blended contribution margin"; fs["B4"]=f"='SKU Margin'!P{tot}"; fs["B4"].number_format=pct
fs["A5"]="   => margin 'hiding' after returns/freight/fees/CAC"; fs["B5"]="=B3-B4"; fs["B5"].number_format=pct; fs["B5"].font=Font(bold=True,color=RED[1:])
fs["A7"]="2. Lowest cash week (13-wk trough)"; fs["B7"]=f"=MIN('13-Week Cash'!B{er}:N{er})"; fs["B7"].number_format=money
fs["A8"]="   Starting cash"; fs["B8"]=START; fs["B8"].number_format=money
fs["A9"]="   => peak cash drawdown in the quarter"; fs["B9"]="=B8-B7"; fs["B9"].number_format=money; fs["B9"].font=Font(bold=True,color=RED[1:])
fs.column_dimensions["A"].width = 46; fs.column_dimensions["B"].width = 14
xlsx = os.path.join(OUT,"DTC-margin-13wk-cash.xlsx"); wb.save(xlsx)

# ============================ CHARTS ========================================
def save(fig, name):
    fig.tight_layout(); fig.savefig(os.path.join(CHARTS, name), bbox_inches="tight"); plt.close(fig)

# (a) margin waterfall: gross margin -> true contribution
fig, ax = plt.subplots(figsize=(7.5, 4.4))
labels = [w[0] for w in waterfall]; vals = [w[1] for w in waterfall]
running = 0;
for i,(lab,v) in enumerate(waterfall):
    if i==0 or i==len(waterfall)-1:
        ax.bar(i, v*100, color=NAVY); running = v*100
    else:
        ax.bar(i, v*100, bottom=running, color=RED); running += v*100
ax.set_xticks(range(len(labels))); ax.set_xticklabels(labels, rotation=20, ha="right")
ax.set_ylabel("% of revenue"); ax.set_title("Margin teardown: reported gross margin → true contribution")
ax.annotate(f"{GM:.0%}", (0, GM*100+1), ha="center", fontweight="bold")
ax.annotate(f"{TC:.0%}", (len(labels)-1, TC*100+1), ha="center", fontweight="bold")
save(fig, "margin_waterfall.png")

# (b) per-SKU true contribution %
order = sorted(rowsP, key=lambda d: d["tc_pct"])
fig, ax = plt.subplots(figsize=(7.5, 4.4))
ax.barh([d["sku"] for d in order], [d["tc_pct"]*100 for d in order],
        color=[RED if d["tc_pct"] < 0.10 else NAVY for d in order])
ax.axvline(0, color="#33415C", lw=1)
ax.set_xlabel("True contribution %"); ax.set_title("True contribution by SKU — who carries, who bleeds")
save(fig, "sku_contribution.png")

# (c) 13-week cash curve
fig, ax = plt.subplots(figsize=(7.5, 4.4))
ax.plot(weeks, ending, color=NAVY, lw=2, marker="o")
ax.axhline(0, color=RED, ls="--", lw=1.2, label="Out of cash")
ax.axhline(START, color=GREY, ls=":", lw=1, label=f"Start ${START:.0f}k")
ax.scatter([trough_wk],[trough], color=RED, zorder=5, s=80)
ax.annotate(f"trough W{trough_wk}: ${trough:.0f}k", (trough_wk, trough),
            textcoords="offset points", xytext=(6,-14), color=RED, fontweight="bold")
ax.set_xlabel("Week"); ax.set_ylabel("Ending cash ($000s)")
ax.set_title("13-week direct cash — mid-quarter trough"); ax.legend()
save(fig, "cash_forecast.png")

# (d) contribution $ by SKU
fig, ax = plt.subplots(figsize=(7.5, 4.4))
o2 = sorted(rowsP, key=lambda d: d["contribution"])
ax.barh([d["sku"] for d in o2], [d["contribution"]/1000 for d in o2],
        color=[RED if d["contribution"] < 0 else NAVY for d in o2])
ax.axvline(0, color="#33415C", lw=1)
ax.set_xlabel("Contribution $ (000s)"); ax.set_title("Contribution dollars by SKU")
save(fig, "contribution_dollars.png")

# ============================ OUTPUTS =======================================
reprice = [d["sku"] for d in rowsP if d["tc_pct"] < 0.10]
summary = {"blended_gross_margin": round(GM,4), "true_contribution_margin": round(TC,4),
           "margin_hiding_pts": round(GM-TC,4), "total_revenue": round(REV,0),
           "cash_start": START, "cash_trough": round(trough,1), "cash_trough_week": trough_wk,
           "peak_drawdown": round(START-trough,1),
           "reprice_or_cut_candidates": reprice}
with open(os.path.join(OUT,"summary.json"),"w") as f: json.dump(summary,f,indent=2)
with open(os.path.join(OUT,"sku_margin.csv"),"w",newline="") as f:
    w = csv.writer(f); w.writerow(["sku","units","revenue","contribution","gross_margin_pct","true_contribution_pct"])
    for d in rowsP: w.writerow([d["sku"],d["units"],round(d["revenue"]),round(d["contribution"]),
                                round(d["gm_pct"],4),round(d["tc_pct"],4)])
with open(os.path.join(OUT,"cash_forecast.csv"),"w",newline="") as f:
    w = csv.writer(f); w.writerow(["week","collections","inventory","adspend","payroll","fixed","other","ending_cash"])
    for i in range(13): w.writerow([weeks[i],collections[i],inventory[i],adspend[i],payroll[i],fixed[i],other[i],round(ending[i],1)])

# ============================ CONSOLE SUMMARY ===============================
print("="*64)
print("  DTC SKU-MARGIN TEARDOWN + 13-WEEK CASH")
print("="*64)
print(f"  Revenue (blended):        ${REV:,.0f}")
print(f"  Reported gross margin:    {GM:.1%}")
print(f"  TRUE contribution margin: {TC:.1%}")
print(f"  Margin hiding:            {GM-TC:.1%}  (after returns/freight/fees/CAC)")
print("-"*64)
print(f"  13-week cash trough:      ${trough:.0f}k in W{trough_wk}"
      f"  (drawdown ${START-trough:.0f}k from ${START:.0f}k){'  *** GOES NEGATIVE ***' if trough < 0 else ''}")
print(f"  Reprice/cut candidates (<10% true contribution): {', '.join(reprice)}")
print("-"*64)
print(f"  Saved: {os.path.basename(xlsx)}, summary.json, sku_margin.csv, cash_forecast.csv")
print(f"         + 4 charts in ./charts/")
print("="*64)
