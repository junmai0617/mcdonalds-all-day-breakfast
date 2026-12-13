"""Rebuild every number used in the All Day Breakfast deck and write analysis_tables.xlsx.

Usage: python analysis/build_analysis_tables.py <folder containing the McD CSVs>
Inputs: McD Weekly Sales.csv, McD Restaurant Facts.csv
"""
import sys
from pathlib import Path
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

src = Path(sys.argv[1] if len(sys.argv) > 1 else ".")
d = pd.read_csv(src / "McD Weekly Sales.csv")
d["wk"] = pd.to_datetime(d.wk_ending, format="%m/%d/%y")
facts = pd.read_csv(src / "McD Restaurant Facts.csv")
dv = d[d.urws.notna()]

LAUNCH = pd.Timestamp("2015-10-10")      # first week ending with All Day Breakfast
PRE_START = pd.Timestamp("2014-10-10")   # 12 months before launch


def same_store_pairs(item, col):
    """Each store-week matched with the same store 52 weeks earlier (both must exist)."""
    x = dv[dv.itemdesc == item].set_index(["REST_KEY", "wk"])[col]
    ly = x.copy()
    ly.index = ly.index.set_levels(ly.index.levels[1] + pd.Timedelta(weeks=52), level=1)
    j = pd.concat([x.rename("cur"), ly.rename("ly")], axis=1).dropna().reset_index()
    j = j[j.wk >= PRE_START]
    j["period"] = np.where(j.wk >= LAUNCH, "post", "pre")
    return j


# ---- traffic (agc taken from item 1 row; agc is store-level, repeated on all item rows)
TRAFFIC_ITEM = "Total All Day Breakfast Items"
tp = same_store_pairs(TRAFFIC_ITEM, "agc")
traffic_total = tp.groupby("period")[["cur", "ly"]].sum().loc[["pre", "post"]]
traffic_weeks = tp.groupby("period").wk.nunique().loc[["pre", "post"]]

store = tp.groupby(["REST_KEY", "period"])[["cur", "ly"]].sum().unstack()
store.columns = [f"{p}_{c}" for c, p in store.columns]
store = store.reset_index().merge(facts[["REST_KEY", "rest_label", "owner_label", "incomeq_label", "urban_label", "County"]], on="REST_KEY")
store = store[["REST_KEY", "rest_label", "owner_label", "incomeq_label", "urban_label", "County", "pre_cur", "pre_ly", "post_cur", "post_ly"]]

t1 = dv[dv.itemdesc == TRAFFIC_ITEM]
full = t1.groupby("REST_KEY").size()
full_stores = full[full >= 179].index
q = t1[t1.REST_KEY.isin(full_stores)].groupby(t1.wk.dt.to_period("Q")).agc.mean()
quarterly = pd.DataFrame({"quarter": q.index.astype(str), "avg_agc": q.values.round(1)})

ja = t1[t1.wk.dt.month <= 8]
annual = ja.groupby(ja.wk.dt.year).agc.mean().round(1)

# ---- product mix
UPT_ITEMS = ["Total All Day Breakfast Items", "Beef Category", "Total McMuffins", "Total Biscuits"]
upt = dv[dv.itemdesc.isin(UPT_ITEMS)].groupby([dv.wk.dt.to_period("Q"), "itemdesc"]).upt.mean().unstack()[UPT_ITEMS].round(1)

YOY_ITEMS = ["Total All Day Breakfast Items", "Total McMuffins", "Hashbrown", "Total Biscuits", "Total McGriddles",
             "Beef Category", "Large Burgers", "Big Mac", "McDouble", "Chicken Category", "Total Fries"]
item_yoy = []
for it in YOY_ITEMS:
    s = same_store_pairs(it, "urws").groupby("period")[["cur", "ly"]].sum()
    item_yoy.append([it, s.loc["pre", "cur"], s.loc["pre", "ly"], s.loc["post", "cur"], s.loc["post", "ly"]])

PRICE_ITEMS = [("All breakfast incl. hash browns", "Total All Day Breakfast Items"), ("McMuffin (avg)", "Total McMuffins"),
               ("Egg McMuffin", "Egg McMuffin"), ("Big Mac", "Big Mac"), ("Large burger (avg)", "Large Burgers")]
post = dv[dv.wk >= LAUNCH]
prices = [(lab, round(post[post.itemdesc == it].wavg_price.mean(), 2)) for lab, it in PRICE_ITEMS]

# ---- data quality
miss = d[d.urws.isna()]
whole_empty = d.groupby(["REST_KEY", "wk"]).urws.apply(lambda s: s.isna().all())
whole_empty = whole_empty[whole_empty].reset_index().groupby("REST_KEY").size()
miss_store = miss.groupby("REST_KEY").agg(missing_rows=("urws", "size"), first_week=("wk", "min"), last_week=("wk", "max"))
miss_store["empty_store_weeks"] = whole_empty.reindex(miss_store.index).fillna(0).astype(int)
miss_store["missing_item_rows_other"] = miss_store.missing_rows - miss_store.empty_store_weeks * 25
miss_store = miss_store.reset_index().merge(facts[["REST_KEY", "rest_label", "REST_TYPE"]], on="REST_KEY")
agc_n = d.groupby(["REST_KEY", "wk"]).agc.nunique()
conflicts = agc_n[agc_n > 1].reset_index().groupby("REST_KEY").size().rename("store_weeks").reset_index().sort_values("store_weeks", ascending=False)
wk = d[d.wk == "2016-01-09"].pivot_table(index="REST_KEY", columns="ItemN", values="urws")
hier = [
    ("Total McMuffins − (Egg + Sausage + Sausage Egg McMuffin)", (wk[3] - wk[4] - wk[5] - wk[6]).mean()),
    ("Total Breakfast Sandwich − (McMuffins + Biscuits + McGriddles + Bagels)", (wk[2] - wk[3] - wk[7] - wk[12] - wk[15]).mean()),
    ("Total All Day Breakfast − (Breakfast Sandwich + Hashbrown)", (wk[1] - wk[2] - wk[11]).mean()),
]

# ================================================================ workbook
wb = Workbook()
H = Font(name="Arial", bold=True, color="FFFFFF")
HF = PatternFill("solid", fgColor="23211C")
B = Font(name="Arial")
NOTE = Font(name="Arial", italic=True, color="6B6860")
TITLE = Font(name="Arial", bold=True, size=13)


def sheet(name, title, note, headers, rows, fmts=None, widths=None):
    ws = wb.create_sheet(name)
    ws["A1"] = title; ws["A1"].font = TITLE
    ws["A2"] = note; ws["A2"].font = NOTE
    for j, h in enumerate(headers, 1):
        c = ws.cell(4, j, h); c.font = H; c.fill = HF; c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, r in enumerate(rows, 5):
        for j, v in enumerate(r, 1):
            if isinstance(v, str) and "{r}" in v:
                v = v.format(r=i)
            if isinstance(v, (np.integer,)):
                v = int(v)
            if isinstance(v, (np.floating,)):
                v = float(v)
            c = ws.cell(i, j, v); c.font = B
            if fmts and fmts[j - 1]:
                c.number_format = fmts[j - 1]
    for j, w in enumerate(widths or [], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"
    return ws


ws = wb.active; ws.title = "README"
readme = [
    ("All Day Breakfast analysis tables", TITLE),
    ("Every number in the client briefing deck comes from one of these sheets. Rebuild with: python analysis/build_analysis_tables.py <folder with the CSVs>", NOTE),
    ("", B),
    ("Definitions", Font(name="Arial", bold=True)),
    ("Traffic = agc, average transactions per day for the week. It is store-level and repeats on every item row; we take the 'Total All Day Breakfast Items' row.", B),
    ("Launch week = week ending 2015-10-10 (first jump in breakfast sales; national launch was Oct 6).", B),
    ("Post period = weeks ending 2015-10-10 to 2016-08-20 (45 weeks). Pre period = the 12 months before (weeks ending 2014-10-11 to 2015-10-03).", B),
    ("Same-store YoY = each store-week paired with the same store 52 weeks earlier, keeping only pairs where both exist; YoY = sum(current) / sum(last year) − 1.", B),
    ("Store lift (pts) = store's post-period YoY minus its pre-period YoY.", B),
    ("upt = units sold per 1,000 transactions. Quarterly upt = simple average over all store-weeks in the quarter.", B),
    ("", B),
    ("Sheet → slide", Font(name="Arial", bold=True)),
    ("Traffic_Summary → slides 2 and 4 (−5.5% → −1.8%)", B),
    ("Traffic_Quarterly → slide 4 chart; Traffic_Annual → '−5% a year' check in slide 3/4 notes", B),
    ("Store_Lift → slides 2, 4 and 6 (49 of 64 improved, 22 of 64 grew); Segment_Lift → slide 6 chart", B),
    ("UPT_Quarterly → slide 5 chart; Item_YoY → slides 5 and 7 (+37% McMuffins, Big Mac / McDouble swings)", B),
    ("Prices → slide 7 chart; Data_Quality → slide 8 table", B),
    ("", B),
    ("Black cells are values computed from the CSVs; YoY, lift, counts and averages are Excel formulas on those values.", NOTE),
]
for i, (t, f) in enumerate(readme, 1):
    ws.cell(i, 1, t).font = f
ws.column_dimensions["A"].width = 150

P = "0.0%"
sheet("Traffic_Summary", "Same-store traffic vs. prior year, before vs. after launch",
      "Sums of daily transactions (agc) over all matched store-weeks.",
      ["Period", "Weeks", "Transactions (current)", "Transactions (same weeks last year)", "YoY"],
      [["Pre (12 months before launch)", traffic_weeks["pre"], traffic_total.loc["pre", "cur"], traffic_total.loc["pre", "ly"], "=C{r}/D{r}-1"],
       ["Post (45 weeks after launch)", traffic_weeks["post"], traffic_total.loc["post", "cur"], traffic_total.loc["post", "ly"], "=C{r}/D{r}-1"]],
      [None, "0", "#,##0", "#,##0", P], [32, 8, 22, 30, 10])

qrows = []
for i, r in quarterly.iterrows():
    row = 5 + i
    qrows.append([r.quarter, r.avg_agc, f"=B{row-4}" if i >= 4 else None, "=B{r}/C{r}-1" if i >= 4 else None])
ws = sheet("Traffic_Quarterly", "Quarterly average daily transactions, 62 stores with near-complete history (slide 4 chart)",
           "YoY compares each quarter to the same quarter a year earlier. 2016Q3 has Jul–Aug only, so its YoY is biased.",
           ["Quarter", "Avg daily transactions", "Same quarter last year", "YoY"], qrows, [None, "#,##0", "#,##0", P], [12, 22, 22, 10])

arows = []
for i, (y, v) in enumerate(annual.items()):
    arows.append([str(y), v, "=B{r}/B%d-1" % (4 + i) if i else None])
sheet("Traffic_Annual", "Average daily transactions, January–August of each year (all stores)",
      "Same months each year so 2016 (data ends in August) is comparable.",
      ["Year", "Avg daily transactions (Jan–Aug)", "Change vs. prior year"], arows, [None, "#,##0", P], [10, 30, 22])

srows = []
for _, r in store.iterrows():
    srows.append([r.REST_KEY, r.rest_label, r.owner_label, r.incomeq_label, r.urban_label, r.County,
                  r.pre_cur, r.pre_ly, r.post_cur, r.post_ly, "=G{r}/H{r}-1", "=I{r}/J{r}-1", "=(L{r}-K{r})*100"])
n = len(srows)
ws = sheet("Store_Lift", "Store-level traffic YoY before and after launch",
           "Lift = post YoY minus pre YoY, in percentage points. Summary counts are below the table.",
           ["REST_KEY", "Restaurant", "Owner", "Income quintile", "Urban type", "County",
            "Pre: transactions", "Pre: last year", "Post: transactions", "Post: last year", "Pre YoY", "Post YoY", "Lift (pts)"],
           srows, ["0", None, None, None, None, None, "#,##0", "#,##0", "#,##0", "#,##0", P, P, "+0.0;-0.0"],
           [9, 34, 11, 20, 17, 18, 15, 15, 15, 15, 9, 9, 10])
last = 4 + n
summ = [("Stores", f"=COUNT(A5:A{last})"), ("Stores with lift > 0 (improved)", f'=COUNTIF(M5:M{last},">0")'),
        ("Stores with post YoY > 0 (grew)", f'=COUNTIF(L5:L{last},">0")'), ("Average lift (pts)", f"=AVERAGE(M5:M{last})")]
for i, (lab, f) in enumerate(summ):
    ws.cell(last + 2 + i, 2, lab).font = Font(name="Arial", bold=True)
    c = ws.cell(last + 2 + i, 13, f); c.font = B; c.number_format = "0.0" if "Average" in lab else "0"

segs = [("Owner", "C", "MCOPCO", "Company-owned"), ("Owner", "C", "LICENSEE", "Licensee")]
for v in sorted(store.incomeq_label.dropna().unique()):
    if v != "NA":
        segs.append(("Income", "D", v, v))
for v in ["KALAMAZOO MI", "KENT MI", "OTTAWA MI", "GRAND TRAVERSE MI"]:
    segs.append(("County", "F", v, v.title().replace(" Mi", " Co.")))
rng = lambda col: f"Store_Lift!${col}$5:${col}${last}"
segrows = [[g, lab, val, f'=COUNTIF({rng(col)},C{{r}})', f'=AVERAGEIF({rng(col)},C{{r}},{rng("K")})',
            f'=AVERAGEIF({rng(col)},C{{r}},{rng("L")})', f'=AVERAGEIF({rng(col)},C{{r}},{rng("M")})'] for g, col, val, lab in segs]
sheet("Segment_Lift", "Average store lift by segment (slide 6 chart)",
      "Simple average across stores in each group. Slide 6 shows only the highest, mid and lowest income groups. 2 stores have income = NA.",
      ["Group", "Label on slide", "Value in Restaurant Facts", "Stores", "Avg pre YoY", "Avg post YoY", "Avg lift (pts)"],
      segrows, [None, None, None, "0", P, P, "+0.0;-0.0"], [10, 24, 24, 8, 13, 13, 14])

urows = [[str(qq)] + list(r.values) for qq, r in upt.iterrows()]
sheet("UPT_Quarterly", "Units sold per 1,000 transactions, quarterly average, all stores (slide 5 chart)",
      "Simple mean of weekly upt over all store-weeks in the quarter.",
      ["Quarter", "All breakfast items", "Beef category", "McMuffins", "Biscuits"], urows,
      [None, "0", "0", "0", "0"], [10, 18, 15, 12, 10])

irows = [[it, a, b, c, e, "=B{r}/C{r}-1", "=D{r}/E{r}-1"] for it, a, b, c, e in item_yoy]
sheet("Item_YoY", "Same-store units sold vs. prior year, before vs. after launch",
      "Units = urws. Big Mac and McDouble swing sharply in both periods, which suggests other promotions.",
      ["Item", "Pre: units", "Pre: last year", "Post: units", "Post: last year", "Pre YoY", "Post YoY"], irows,
      [None, "#,##0", "#,##0", "#,##0", "#,##0", P, P], [30, 14, 14, 14, 14, 10, 10])

sheet("Prices", "Weighted average price after launch (slide 7 chart)",
      "Mean of wavg_price over all store-weeks from 2015-10-10. The all-breakfast average includes hash browns, which pulls it down.",
      ["Item", "Avg price ($)"], [[a, b] for a, b in prices], [None, "$0.00"], [32, 14])

ws = sheet("Data_Quality", "Data quality checks (slide 8 table)",
           "Empty store-week = all 25 item rows blank. Other missing rows = item rows blank in weeks where the store otherwise reported.",
           ["REST_KEY", "Restaurant", "Type", "Missing rows", "Empty store-weeks", "Other missing item rows", "First missing week", "Last missing week"],
           [[r.REST_KEY, r.rest_label, r.REST_TYPE, r.missing_rows, r.empty_store_weeks, r.missing_item_rows_other,
             r.first_week.date().isoformat(), r.last_week.date().isoformat()] for _, r in miss_store.sort_values("missing_rows", ascending=False).iterrows()],
           ["0", None, None, "#,##0", "0", "0", None, None], [9, 34, 14, 13, 17, 22, 17, 17])
r0 = 5 + len(miss_store) + 1
ws.cell(r0, 2, "Total missing rows").font = Font(name="Arial", bold=True)
ws.cell(r0, 4, f"=SUM(D5:D{r0-2})").number_format = "#,##0"
ws.cell(r0 + 1, 2, "Share of all 302,400 rows").font = Font(name="Arial", bold=True)
c = ws.cell(r0 + 1, 4, f"=D{r0}/302400"); c.number_format = "0.00%"

r1 = r0 + 3
ws.cell(r1, 1, "Store-weeks where agc differs across item rows (should be one value)").font = Font(name="Arial", bold=True)
ws.cell(r1 + 1, 1, "REST_KEY").font = Font(name="Arial", bold=True); ws.cell(r1 + 1, 2, "Store-weeks").font = Font(name="Arial", bold=True)
for i, (_, r) in enumerate(conflicts.iterrows()):
    ws.cell(r1 + 2 + i, 1, int(r.REST_KEY)); ws.cell(r1 + 2 + i, 2, int(r.store_weeks))
end = r1 + 2 + len(conflicts)
ws.cell(end, 1, "Total").font = Font(name="Arial", bold=True)
ws.cell(end, 2, f"=SUM(B{r1+2}:B{end-1})")

r2 = end + 2
ws.cell(r2, 1, "Item hierarchy check, week ending 2016-01-09, average units per store").font = Font(name="Arial", bold=True)
for i, (lab, v) in enumerate(hier):
    ws.cell(r2 + 1 + i, 2, lab); c = ws.cell(r2 + 1 + i, 4, round(float(v), 1)); c.number_format = "0.0"
ws.cell(r2 + 4, 2, "0 means the total equals the sum of its parts.").font = NOTE

for w in wb.worksheets:
    for row in w.iter_rows():
        for c in row:
            if c.font.name != "Arial":
                c.font = Font(name="Arial", bold=c.font.bold, italic=c.font.italic, color=c.font.color, size=c.font.size)
wb.calculation.fullCalcOnLoad = True
wb.save("analysis_tables.xlsx")

# console check against deck numbers
pre = traffic_total.loc["pre"]; po = traffic_total.loc["post"]
s = store.assign(pre=store.pre_cur / store.pre_ly - 1, post=store.post_cur / store.post_ly - 1)
s["lift"] = (s.post - s.pre) * 100
print(f"traffic YoY pre {pre.cur/pre.ly-1:.2%} post {po.cur/po.ly-1:.2%} | improved {(s.lift>0).sum()} grew {(s.post>0).sum()} of {len(s)}")
print(s.groupby("owner_label").lift.mean().round(1).to_dict(), s.groupby("County").lift.mean().round(1).to_dict())
print(s.groupby("incomeq_label").lift.mean().round(1).to_dict())
print("missing", int(miss_store.missing_rows.sum()), "conflicts", int(conflicts.store_weeks.sum()), "prices", prices)
print("annual", annual.to_dict())
