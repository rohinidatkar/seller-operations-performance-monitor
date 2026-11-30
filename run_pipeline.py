"""Load Olist CSVs -> SQLite -> seller metrics via SQL -> flags -> CSV + Excel dashboard.
Usage:  python src/run_pipeline.py              (real Olist files in data/raw/)
        python src/run_pipeline.py --demo       (synthetic test files in data/demo/)"""
import sys, sqlite3, pathlib
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.chart import BarChart, Reference

DEMO = "--demo" in sys.argv
SRC = pathlib.Path("data/demo" if DEMO else "data/raw")
OUT = pathlib.Path("outputs"); OUT.mkdir(exist_ok=True)
XLSX = OUT / ("seller_performance_dashboard_DEMO.xlsx" if DEMO else "seller_performance_dashboard.xlsx")

# Flag thresholds (editable in the workbook's Assumptions sheet; these mirror it for the CSV export)
A = {"min_orders": 30, "late_mult": 2.0, "cancel_mult": 2.0, "review_max": 3.5, "trend_pp": 0.10, "min_recent": 10}

# ---------- 1. load + SQL
need = {"orders": "olist_orders_dataset.csv", "order_items": "olist_order_items_dataset.csv",
        "order_reviews": "olist_order_reviews_dataset.csv", "sellers": "olist_sellers_dataset.csv"}
missing = [f for f in need.values() if not (SRC / f).exists()]
if missing:
    sys.exit(f"Missing {missing} in {SRC}/. Download the Olist dataset from Kaggle "
             "(olistbr/brazilian-ecommerce) and place the CSVs in data/raw/.")
con = sqlite3.connect(":memory:")
for t, f in need.items():
    pd.read_csv(SRC / f).to_sql(t, con, index=False)
con.executescript(pathlib.Path("sql/seller_metrics.sql").read_text())
m = pd.read_sql("SELECT * FROM seller_metrics", con)

# ---------- 2. flags (same logic as the Excel formulas)
plat_late = m.late_orders.sum() / m.delivered_orders.sum()
plat_cancel = m.cancelled_orders.sum() / m.orders.sum()
m["late_rate"] = (m.late_orders / m.delivered_orders.where(m.delivered_orders > 0)).fillna(0)
m["cancel_rate"] = m.cancelled_orders / m.orders
m["recent_late_rate"] = (m.recent_late / m.recent_delivered.where(m.recent_delivered > 0)).fillna(0)
m["prior_late_rate"] = (m.prior_late / m.prior_delivered.where(m.prior_delivered > 0)).fillna(0)
big = m.orders >= A["min_orders"]
m["late_flag"] = (big & (m.late_rate >= A["late_mult"] * plat_late)).astype(int)
m["cancel_flag"] = (big & (m.cancel_rate >= A["cancel_mult"] * plat_cancel)).astype(int)
m["review_flag"] = (big & (m.avg_review_score.fillna(0) > 0) & (m.avg_review_score <= A["review_max"])).astype(int)
m["trend_flag"] = ((m.recent_delivered >= A["min_recent"]) & (m.recent_late_rate - m.prior_late_rate >= A["trend_pp"])).astype(int)
m["flag_count"] = m[["late_flag", "cancel_flag", "review_flag", "trend_flag"]].sum(axis=1)
m["priority"] = m.flag_count.map(lambda f: "High" if f >= 2 else ("Medium" if f == 1 else "OK"))
m = m.sort_values(["flag_count", "late_rate", "orders"], ascending=False).reset_index(drop=True)
m.to_csv(OUT / "seller_metrics_flagged.csv", index=False)
st = (m.groupby("seller_state").agg(sellers=("seller_id", "count"), orders=("orders", "sum"), delivered=("delivered_orders", "sum"),
      late=("late_orders", "sum"), cancelled=("cancelled_orders", "sum"), flagged=("flag_count", lambda s: (s >= 1).sum()))
      .assign(late_rate=lambda d: d.late / d.delivered, cancel_rate=lambda d: d.cancelled / d.orders)
      .sort_values("orders", ascending=False).reset_index())
st.to_csv(OUT / "regions.csv", index=False)

# ---------- 3. Excel dashboard (formulas stay live)
F = lambda **k: Font(**{"name": "Arial", "size": 10, **k})
HDR = PatternFill("solid", fgColor="1F3864"); HF = Font(name="Arial", size=10, bold=True, color="FFFFFF")
wb = Workbook()
ws_sum = wb.active; ws_sum.title = "Summary"
ws_as = wb.create_sheet("Assumptions"); ws_m = wb.create_sheet("Seller Metrics")
ws_f = wb.create_sheet("Flagged Sellers"); ws_r = wb.create_sheet("Regions"); ws_d = wb.create_sheet("Definitions")
n = len(m); last = n + 1

def header(ws, row, cols):
    for i, c in enumerate(cols, 1):
        x = ws.cell(row=row, column=i, value=c); x.font = HF; x.fill = HDR
        x.alignment = Alignment(wrap_text=True, vertical="center")

# Assumptions
ws_as["A1"] = "Flag thresholds (blue cells are inputs: change them and every flag recalculates)"; ws_as["A1"].font = F(bold=True)
rows = [("Minimum orders for a seller to be flagged", A["min_orders"], "0"), ("Late-rate multiple of platform average", A["late_mult"], "0.0x"),
        ("Cancel-rate multiple of platform average", A["cancel_mult"], "0.0x"), ("Average review at or below", A["review_max"], "0.0"),
        ("Late-rate rise, last 90 days vs earlier (fraction, 0.10 = 10 pp)", A["trend_pp"], "0.0%"),
        ("Minimum delivered orders in last 90 days for trend flag", A["min_recent"], "0")]
for i, (lab, v, nf) in enumerate(rows, 3):
    ws_as.cell(row=i, column=1, value=lab).font = F()
    c = ws_as.cell(row=i, column=2, value=v); c.font = F(color="0000FF"); c.number_format = nf
    c.fill = PatternFill("solid", fgColor="FFFF00")
ws_as["A10"] = "These are analyst-chosen starting thresholds, not industry standards. Tune them to the business's tolerance."; ws_as["A10"].font = F(italic=True)
ws_as.column_dimensions["A"].width = 70

# Seller Metrics
cols = ["seller_id", "state", "city", "orders", "delivered_orders", "late_orders", "cancelled_orders", "avg_delivery_days", "avg_review_score",
        "recent_delivered", "recent_late", "prior_delivered", "prior_late", "late_rate", "cancel_rate", "recent_late_rate", "prior_late_rate",
        "late_flag", "cancel_flag", "review_flag", "trend_flag", "flag_count", "priority"]
header(ws_m, 1, cols)
raw = m[["seller_id", "seller_state", "seller_city", "orders", "delivered_orders", "late_orders", "cancelled_orders", "avg_delivery_days",
         "avg_review_score", "recent_delivered", "recent_late", "prior_delivered", "prior_late"]].sort_values("seller_id")
for r, row in enumerate(raw.itertuples(index=False), 2):
    for c, v in enumerate(row, 1):
        ws_m.cell(row=r, column=c, value=None if pd.isna(v) else v).font = F()
    ws_m.cell(row=r, column=14, value=f"=IFERROR(F{r}/E{r},0)")
    ws_m.cell(row=r, column=15, value=f"=IFERROR(G{r}/D{r},0)")
    ws_m.cell(row=r, column=16, value=f"=IFERROR(K{r}/J{r},0)")
    ws_m.cell(row=r, column=17, value=f"=IFERROR(M{r}/L{r},0)")
    ws_m.cell(row=r, column=18, value=f"=IF(AND(D{r}>=Assumptions!$B$3,N{r}>=Assumptions!$B$4*Summary!$B$6),1,0)")
    ws_m.cell(row=r, column=19, value=f"=IF(AND(D{r}>=Assumptions!$B$3,O{r}>=Assumptions!$B$5*Summary!$B$7),1,0)")
    ws_m.cell(row=r, column=20, value=f"=IF(AND(D{r}>=Assumptions!$B$3,I{r}>0,I{r}<=Assumptions!$B$6),1,0)")
    ws_m.cell(row=r, column=21, value=f"=IF(AND(J{r}>=Assumptions!$B$8,P{r}-Q{r}>=Assumptions!$B$7),1,0)")
    ws_m.cell(row=r, column=22, value=f"=SUM(R{r}:U{r})")
    ws_m.cell(row=r, column=23, value=f'=IF(V{r}>=2,"High",IF(V{r}=1,"Medium","OK"))')
    for c in range(14, 24): ws_m.cell(row=r, column=c).font = F()
    for c in range(14, 18): ws_m.cell(row=r, column=c).number_format = "0.0%"
ws_m.freeze_panes = "B2"; ws_m.auto_filter.ref = f"A1:W{last}"
for i in range(1, 24): ws_m.column_dimensions[ws_m.cell(row=1, column=i).column_letter].width = 14
ws_m.conditional_formatting.add(f"W2:W{last}", CellIsRule(operator="equal", formula=['"High"'], fill=PatternFill("solid", bgColor="F8CBAD")))
ws_m.conditional_formatting.add(f"W2:W{last}", CellIsRule(operator="equal", formula=['"Medium"'], fill=PatternFill("solid", bgColor="FFE699")))
ws_m.conditional_formatting.add(f"N2:N{last}", ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="F4B183"))
SM = "'Seller Metrics'!"
# Summary
ws_sum["A1"] = "Seller Operations Performance Monitor" + ("  (DEMO DATA: synthetic, not Olist)" if DEMO else ""); ws_sum["A1"].font = F(bold=True, size=14)
kp = [("Sellers analysed", f"=COUNTA({SM}A2:A{last})", "#,##0"), ("Seller-orders", f"=SUM({SM}D2:D{last})", "#,##0"),
      ("Platform late-delivery rate", f"=SUM({SM}F2:F{last})/SUM({SM}E2:E{last})", "0.0%"),
      ("Platform cancellation rate", f"=SUM({SM}G2:G{last})/SUM({SM}D2:D{last})", "0.0%"),
      ("Average review score (order-weighted)", f"=SUMPRODUCT({SM}D2:D{last},{SM}I2:I{last})/SUMIF({SM}I2:I{last},\">0\",{SM}D2:D{last})", "0.00"),
      ("Sellers with at least one flag", f'=COUNTIF({SM}V2:V{last},">=1")', "#,##0"),
      ("High-priority sellers (2+ flags)", f'=COUNTIF({SM}W2:W{last},"High")', "#,##0"),
      ("Medium-priority sellers (1 flag)", f'=COUNTIF({SM}W2:W{last},"Medium")', "#,##0"),
      ("Share of late orders from flagged sellers", f'=SUMIF({SM}V2:V{last},">=1",{SM}F2:F{last})/SUM({SM}F2:F{last})', "0.0%"),
      ("Share of sellers flagged", "=B8/B3", "0.0%")]
# layout: row 3 = sellers, 4 = orders, 6 = late rate, 7 = cancel rate (kept fixed for references)
slots = [3, 4, 6, 7, 5, 8, 9, 10, 11, 12]
ws_sum["A2"] = "KPI"; ws_sum["B2"] = "Value"
for c in ("A2", "B2"): ws_sum[c].font = HF; ws_sum[c].fill = HDR
for (lab, f, nf), r in zip(kp, slots):
    ws_sum.cell(row=r, column=1, value=lab).font = F()
    c = ws_sum.cell(row=r, column=2, value=f); c.number_format = nf; c.font = F()
ws_sum["B12"] = "=B8/B3"; ws_sum["B12"].number_format = "0.0%"
ws_sum["A14"] = "Flag thresholds live on the Assumptions sheet. Metrics are on a seller-order basis (an order with several sellers counts once per seller)."
ws_sum["A14"].font = F(italic=True); ws_sum.column_dimensions["A"].width = 52; ws_sum.column_dimensions["B"].width = 16

# Flagged Sellers (static snapshot at default thresholds, sorted)
ws_f["A1"] = "Flagged sellers at the default thresholds (snapshot from the pipeline; the live flags are on 'Seller Metrics')"; ws_f["A1"].font = F(italic=True)
fc = ["seller_id", "seller_state", "orders", "late_rate", "cancel_rate", "avg_review_score", "recent_late_rate", "flag_count", "priority"]
header(ws_f, 2, fc)
fl = m[m.flag_count >= 1][fc].head(200)
for r, row in enumerate(fl.itertuples(index=False), 3):
    for c, v in enumerate(row, 1):
        x = ws_f.cell(row=r, column=c, value=None if pd.isna(v) else v); x.font = F()
        if c in (4, 5, 7): x.number_format = "0.0%"
for i in range(1, 10): ws_f.column_dimensions[ws_f.cell(row=2, column=i).column_letter].width = 16

# Regions (formulas)
header(ws_r, 1, ["state", "sellers", "orders", "delivered", "late_orders", "cancelled", "late_rate", "cancel_rate", "flagged_sellers", "flagged_share"])
for r, s in enumerate(st.seller_state, 2):
    ws_r.cell(row=r, column=1, value=s)
    ws_r.cell(row=r, column=2, value=f"=COUNTIF({SM}$B$2:$B${last},A{r})")
    ws_r.cell(row=r, column=3, value=f"=SUMIF({SM}$B$2:$B${last},A{r},{SM}$D$2:$D${last})")
    ws_r.cell(row=r, column=4, value=f"=SUMIF({SM}$B$2:$B${last},A{r},{SM}$E$2:$E${last})")
    ws_r.cell(row=r, column=5, value=f"=SUMIF({SM}$B$2:$B${last},A{r},{SM}$F$2:$F${last})")
    ws_r.cell(row=r, column=6, value=f"=SUMIF({SM}$B$2:$B${last},A{r},{SM}$G$2:$G${last})")
    ws_r.cell(row=r, column=7, value=f"=IFERROR(E{r}/D{r},0)")
    ws_r.cell(row=r, column=8, value=f"=IFERROR(F{r}/C{r},0)")
    ws_r.cell(row=r, column=9, value=f'=COUNTIFS({SM}$B$2:$B${last},A{r},{SM}$V$2:$V${last},">=1")')
    ws_r.cell(row=r, column=10, value=f"=IFERROR(I{r}/B{r},0)")
    for c in range(1, 11): ws_r.cell(row=r, column=c).font = F()
    for c in (7, 8, 10): ws_r.cell(row=r, column=c).number_format = "0.0%"
rl = len(st) + 1
ws_r.conditional_formatting.add(f"G2:G{rl}", ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="F4B183"))
ch = BarChart(); ch.type = "col"; ch.title = "Late-delivery rate by seller state"; ch.roundedCorners = False
ch.add_data(Reference(ws_r, min_col=7, min_row=1, max_row=min(rl, 16)), titles_from_data=True)
ch.set_categories(Reference(ws_r, min_col=1, min_row=2, max_row=min(rl, 16)))
ch.legend = None; ch.x_axis.delete = False; ch.y_axis.delete = False; ch.y_axis.number_format = "0%"
ch.height, ch.width = 8, 16
ws_r.add_chart(ch, "L2")

# Definitions
defs = ["late delivery: order delivered after its estimated delivery date (delivered orders only)",
        "late_rate = late_orders / delivered_orders;  cancel_rate = cancelled_orders / orders",
        "avg_delivery_days: purchase to customer delivery, delivered orders only (SQL output)",
        "avg_review_score: mean of order-level review scores (SQL output)",
        "recent = purchases in the last 90 days of the dataset; prior = everything earlier",
        "Flags: late (rate >= multiple of platform rate), cancel (same), review (avg <= threshold), trend (recent late rate rose by the set margin). All need minimum volume.",
        "Priority: High = 2+ flags, Medium = 1 flag, OK = none"]
ws_d["A1"] = "Definitions"; ws_d["A1"].font = F(bold=True)
for i, d in enumerate(defs, 2): ws_d.cell(row=i, column=1, value=d).font = F()
ws_d.column_dimensions["A"].width = 130
wb.save(XLSX)
print(f"seller metrics: {len(m)} sellers | platform late {plat_late:.3%} | cancel {plat_cancel:.3%} | flagged {int((m.flag_count>=1).sum())} "
      f"(high {int((m.priority=='High').sum())}) | wrote {XLSX}")
