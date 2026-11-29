# Executed inside build_model.py (shares its namespace): Final_Evaluation, Strategy (Porter + BCG) and Dashboard sheets.
# Every number is a live formula pointing at the sheet that computes it, so the workbook carries the deck's final answer.
from openpyxl.chart import ScatterChart, Reference as _Ref, Series as _Ser

_COL = {"DLF": "B", "GPL": "C", "PML": "D"}
_RV = {"DLF": 5, "GPL": 6, "PML": 7}
_NAVC = {"DLF": NAVR["dlf_nav_ps"], "GPL": NAVR["gpl_emb_ps"], "PML": NAVR["pml_nav_ps"]}

# ------------------------------------------------------------------ Final_Evaluation
fe = sheet("Final_Evaluation", "Final evaluation: weighted fair value and rating",
           "Half on DCF (average of our bottom-up beta and Damodaran's industry beta), a quarter each on peer P/E and the brokers' asset method. Blue = weights you can change.",
           [52, 14, 14, 14, 4, 26, 12])
hdr(fe, 4, ["₹ per share", "DLF", "Godrej", "Phoenix"])
put(fe, 4, 6, "Method weights (inputs)", font=F_B)
put(fe, 5, 6, "DCF"); put(fe, 5, 7, 0.5, PCT, F_IN, FILL_IN)
put(fe, 6, 6, "Peer median P/E"); put(fe, 6, 7, 0.25, PCT, F_IN, FILL_IN)
put(fe, 7, 6, "Brokers' asset method"); put(fe, 7, 7, 0.25, PCT, F_IN, FILL_IN)
put(fe, 8, 6, "Check: sum of weights"); put(fe, 8, 7, "=SUM(G5:G7)", PCT, F_B)
put(fe, 10, 6, "Rating bands (upside)", font=F_B)
for i, (lab, v) in enumerate([("Buy above", 0.15), ("Hold down to", -0.15), ("Reduce down to", -0.50)]):
    put(fe, 11 + i, 6, lab); put(fe, 11 + i, 7, v, PCT, F_IN, FILL_IN)
put(fe, 14, 6, "Below −50% = Sell", font=F_NOTE)
rows_fe = [
    ("Share price, 30 Oct 2026", lambda co, c: f"={PX[co][3]}", NUM),
    ("DCF with our bottom-up beta (lens A)", lambda co, c: f"={DCF[co]['vps']}", NUM),
    ("DCF with Damodaran's industry beta (lens B)", lambda co, c: f"={DCF[co]['vpsB']}", NUM),
    ("DCF: average of the two", lambda co, c: f"=AVERAGE({c}6:{c}7)", NUM),
    ("Earnings per share FY26 (PAT ÷ shares)", lambda co, c: f"=RelVal!G{_RV[co]}/RelVal!C{_RV[co]}", NUM2),
    ("Peer median P/E (10 developers)", lambda co, c: "=RelVal!$M$22", X),
    ("Value at peer median P/E = EPS × median P/E", lambda co, c: f"={c}9*{c}10", NUM),
    ("Brokers' asset method (NAV / embedded profit)", lambda co, c: f"={_NAVC[co]}", NUM),
    ("Weighted fair value", lambda co, c: f"=$G$5*{c}8+$G$6*{c}11+$G$7*{c}12", NUM),
    ("Upside / (downside) vs price", lambda co, c: f"={c}13/{c}5-1", PCT),
    ("Rating", lambda co, c: f'=IF({c}14>$G$11,"Buy",IF({c}14>=$G$12,"Hold",IF({c}14>=$G$13,"Reduce","Sell")))', None),
]
for i, (lab, f, fmt) in enumerate(rows_fe):
    r_ = 5 + i
    key = lab.startswith(("Weighted", "Upside", "Rating", "DCF: average"))
    put(fe, r_, 1, lab, font=F_B if key else F_N)
    for co in TARGETS:
        c = _COL[co]
        put(fe, r_, " ABCD".index(c), f(co, c), fmt, F_B if key else F_N, FILL_KEY if key else None)
note(fe, 17, "Why half on the DCF: only a cash-flow method can show whether the whole sector is overpriced; peers cannot, since they may all be expensive together.")
note(fe, 18, "Why average two DCFs: our bottom-up beta (12 large developers) may run high; Damodaran's industry beta (156 firms) is pulled down by thinly traded small caps. Neither is relied on alone.")
note(fe, 19, "Sources: DCF_DLF / DCF_GPL / DCF_PML (rows 49 and Y35), RelVal (peer P/E), NAV_SOTP (brokers' method).")

# ------------------------------------------------------------------ Strategy: Porter + BCG
stg = sheet("Strategy", "Strategy: Porter's five forces and the BCG matrix",
            "Module 2. Qualitative judgements, each tied to evidence; positions on the BCG chart are our judgement from ANAROCK market growth, bookings and market share.",
            [26, 16, 62, 16, 16, 16])
hdr(stg, 4, ["Porter's five forces", "Strength", "Why (evidence)"])
PORTER = [("Threat of new entrants", "Low–medium", "Land, approvals and buyer trust are hard to get; after RERA buyers prefer listed brands"),
          ("Supplier power", "High", "Owners of good urban land can name their price; land is the scarce input"),
          ("Buyer power", "Medium", "Mid-market buyers shop on price; luxury buyers less price-sensitive"),
          ("Threat of substitutes", "Medium", "Renting and REITs for homes and offices; online shopping for malls"),
          ("Rivalry", "High but easing", "Many small builders, now consolidating; top-7-city volumes grew only 1.3% a year since 2014")]
for i, row in enumerate(PORTER):
    for j, v in enumerate(row):
        put(stg, 5 + i, 1 + j, v)
hdr(stg, 12, ["BCG matrix: business", "Quadrant", "Why", "Relative market share (0 = low, 1 = high)", "Market growth (0 = low, 1 = high)"])
BCGR = [("DLF luxury homes", "Star", "Leading Gurugram luxury share; luxury bookings grew strongly", 0.89, 0.65),
        ("Godrej, core cities", "Star", "Top-3 share in Mumbai, Pune, NCR; bookings +16% vs market +6%", 0.93, 0.83),
        ("Godrej, new cities", "Question mark", "Fast-growing markets, small share so far; buying land", 0.43, 0.73),
        ("DLF offices (DCCDL)", "Cash cow", "Largest Grade-A office portfolio in NCR; steady rent, slower growth", 0.93, 0.35),
        ("Phoenix malls", "Cash cow", "India's largest mall owner; high-margin rent, growth from new malls", 0.87, 0.17)]
for i, row in enumerate(BCGR):
    for j, v in enumerate(row):
        put(stg, 13 + i, 1 + j, v, NUM2 if j >= 3 else None, F_IN if j >= 3 else F_N, FILL_IN if j >= 3 else None)
note(stg, 19, "Quadrants: Star = high growth, high share; Question mark = high growth, low share; Cash cow = low growth, high share; Dog = low growth, low share. No business is a dog.")
note(stg, 20, "Link to the valuation: developers need little capital once land is bought (sales-to-capital 2.0); malls need heavy capital up front (0.5).")
sc_ = ScatterChart(); sc_.title = "BCG matrix (right = higher share, up = higher growth)"; sc_.style = 13
sc_.x_axis.title = "Relative market share"; sc_.y_axis.title = "Market growth"
sc_.x_axis.scaling.min = 0; sc_.x_axis.scaling.max = 1; sc_.y_axis.scaling.min = 0; sc_.y_axis.scaling.max = 1
for i in range(len(BCGR)):
    s_ = _Ser(_Ref(stg, min_col=5, min_row=13 + i), _Ref(stg, min_col=4, min_row=13 + i), title=BCGR[i][0])
    s_.marker.symbol = "circle"; s_.marker.size = 12; s_.graphicalProperties.line.noFill = True
    sc_.series.append(s_)
sc_.height, sc_.width = 9, 15
stg.add_chart(sc_, "A22")

# ------------------------------------------------------------------ Dashboard
db = sheet("Dashboard", "Dashboard: the answer on one page",
           "Are the share prices of DLF, Godrej Properties and Phoenix Mills justified by the cash these businesses will earn? Every cell links to the sheet that computes it.",
           [46, 14, 14, 14, 4, 40])
hdr(db, 4, ["Key number", "DLF", "Godrej", "Phoenix"])
DBR = [("Share price (₹)", lambda co, c: f"=Final_Evaluation!{c}5", NUM),
       ("Beta used", lambda co, c: f"=WACC!{c}6", NUM2),
       ("Cost of equity", lambda co, c: f"=WACC!{c}8", PCT),
       ("WACC", lambda co, c: f"=WACC!{c}24", PCT),
       ("DCF value, our beta (₹)", lambda co, c: f"=Final_Evaluation!{c}6", NUM),
       ("DCF value, industry beta (₹)", lambda co, c: f"=Final_Evaluation!{c}7", NUM),
       ("Value at peer median P/E (₹)", lambda co, c: f"=Final_Evaluation!{c}11", NUM),
       ("Brokers' asset method (₹)", lambda co, c: f"=Final_Evaluation!{c}12", NUM),
       ("Growth for ever the price implies (reverse DCF)", lambda co, c: f"=Scenarios_Implied!{c}13", PCT),
       ("Weighted fair value (₹)", lambda co, c: f"=Final_Evaluation!{c}13", NUM),
       ("Upside / (downside)", lambda co, c: f"=Final_Evaluation!{c}14", PCT),
       ("Rating", lambda co, c: f"=Final_Evaluation!{c}15", None)]
for i, (lab, f, fmt) in enumerate(DBR):
    r_ = 5 + i; key = lab.startswith(("Weighted", "Upside", "Rating"))
    put(db, r_, 1, lab, font=F_B if key else F_N)
    for co in TARGETS:
        c = _COL[co]
        put(db, r_, " ABCD".index(c), f(co, c), fmt, F_B if key else F_N, FILL_KEY if key else None)
put(db, 4, 6, "How to read it", font=F_B)
for i, t in enumerate(["Our base-case long-run growth is 5.5% a year.",
                       "The reverse DCF row is the growth the price needs, other inputs held fixed.",
                       "Godrej: close to fair value. DLF and Phoenix: priced for decades of fast growth.",
                       "Change a blue input (e.g. Inputs, DCF growth, method weights) and this page updates.",
                       "Walk-through of the whole workbook: see Start_Here."]):
    put(db, 5 + i, 6, t)
bcD = BarChart(); bcD.type = "col"; bcD.title = "Weighted fair value vs share price (₹)"; bcD.height, bcD.width = 7.5, 15
bcD.add_data(_Ref(db, min_col=1, max_col=4, min_row=5, max_row=5), from_rows=True, titles_from_data=True)
bcD.add_data(_Ref(db, min_col=1, max_col=4, min_row=14, max_row=14), from_rows=True, titles_from_data=True)
bcD.set_categories(_Ref(db, min_col=2, max_col=4, min_row=4))
db.add_chart(bcD, "A19")
