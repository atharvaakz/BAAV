"""v2 charts: long cycle, drawdowns, rolling beta, rate sensitivity, housing, lens comparison, terminal grid, cap rates."""
import json, pathlib
import numpy as np, pandas as pd
import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
ROOT = pathlib.Path(__file__).resolve().parents[1]; V2 = ROOT / "data/processed/v2"
N = json.loads((ROOT / "data/processed/numbers.json").read_text())
INK, MUTE, GRID = "#111418", "#6E737A", "#E6E7E9"
for _f in (pathlib.Path(__file__).resolve().parents[1] / "assets/fonts/plex").glob("*.ttf"):
    __import__("matplotlib.font_manager").font_manager.fontManager.addfont(str(_f))

C = {"DLF": "#1F3A5F", "GPL": "#D9481C", "PML": "#8E9AAF", "IDX": "#C3C7CC", "N50": "#111418"}
plt.rcParams.update({"font.family": "IBM Plex Sans", "font.size": 10, "axes.edgecolor": MUTE, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.6, "axes.axisbelow": True, "axes.titleweight": "semibold",
                     "axes.titlesize": 11, "axes.titlelocation": "left", "axes.facecolor": "none", "savefig.bbox": "tight"})
def save(fig, name):
    for d, fc in [(ROOT / "reports/charts", "white"), (ROOT / "reports/charts/deck", "white")]:
        d.mkdir(parents=True, exist_ok=True); fig.savefig(d / f"{name}.png", dpi=200, facecolor=fc)
    plt.close(fig)

px = pd.read_csv(V2 / "monthly_adjclose_max.csv", index_col=0, parse_dates=True)
# 1. long cycle: indexed to 100 at Jan-2010 (log scale) + drawdown panel
start = "2010-07-31"
sub = px.loc[start:, ["DLF", "GODREJPROP", "PHOENIXLTD", "NIFTYREALTY", "NIFTY50"]]
idx = sub / sub.iloc[0] * 100
fig, (a1, a2) = plt.subplots(2, 1, figsize=(11, 5.2), sharex=True, gridspec_kw={"height_ratios": [2, 1]})
for k, col, lab in [("DLF", C["DLF"], "DLF"), ("GODREJPROP", C["GPL"], "Godrej Properties"), ("PHOENIXLTD", C["PML"], "Phoenix Mills"),
                    ("NIFTYREALTY", C["IDX"], "Nifty Realty"), ("NIFTY50", C["N50"], "Nifty 50")]:
    a1.plot(idx.index, idx[k], color=col, lw=2 if k in ("DLF", "GODREJPROP", "PHOENIXLTD") else 1.3, ls="-" if k != "NIFTY50" else "--", label=lab)
    dd = px[k].loc["2007-01-31":] / px[k].loc["2007-01-31":].cummax() - 1
    if k != "NIFTY50":
        a2.plot(dd.index, dd, color=col, lw=1.4)
a1.set_yscale("log"); a1.set_title("Value of ₹100 invested in July 2010, dividends included (log scale)"); a1.legend(frameon=False, fontsize=8, ncol=2, loc="upper left")
for x, t in [("2013-08-31", "Taper\ntantrum"), ("2016-11-30", "Demonetisation\n+ RERA"), ("2020-03-31", "COVID"), ("2008-10-31", "")]:
    if pd.Timestamp(x) >= pd.Timestamp(start):
        a1.axvline(pd.Timestamp(x), color=MUTE, lw=0.7, ls=":"); a1.text(pd.Timestamp(x), a1.get_ylim()[0] * 1.08, t, fontsize=7.5, color=MUTE, ha="center", va="bottom")
a2.set_title("How far each share is below its previous high (since 2007)"); a2.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1, decimals=0))
fig.tight_layout(); save(fig, "long_cycle")

# 2. rolling beta
rb = pd.read_csv(V2 / "rolling_beta_36m.csv", index_col=0, parse_dates=True)
fig, ax = plt.subplots(figsize=(10, 3.2))
for c, col in [("DLF", C["DLF"]), ("Godrej Properties", C["GPL"]), ("Phoenix Mills", C["PML"]), ("Nifty Realty", C["IDX"])]:
    ax.plot(rb.index, rb[c], color=col, lw=1.8 if c != "Nifty Realty" else 1.2, label=c)
ax.axhline(1, color=INK, lw=0.8, ls=":"); ax.set_title("Beta is not a constant: rolling 36-month beta vs Nifty 50"); ax.legend(frameon=False, fontsize=8, ncol=4)
save(fig, "rolling_beta")

# 3. rate sensitivity (two-factor)
tf = pd.read_csv(V2 / "two_factor.csv", index_col=0)
fig, ax = plt.subplots(figsize=(7.5, 3.2))
order = tf["per_100bp"].sort_values().index
cols = [C["DLF"] if n == "DLF" else C["GPL"] if n.startswith("Godrej") else C["PML"] if n.startswith("Phoenix") else "#C9CDD2" for n in order]
ax.barh(order, tf.loc[order, "per_100bp"], color=cols)
for i, n in enumerate(order):
    ax.text(tf.loc[n, "per_100bp"] - 0.002 if tf.loc[n, "per_100bp"] < 0 else 0.001, i, f"t = {tf.loc[n, 't_rate']:.1f}", va="center",
            ha="right" if tf.loc[n, "per_100bp"] < 0 else "left", fontsize=8, color=INK)
ax.axvline(0, color=INK, lw=0.8); ax.xaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1, decimals=0))
ax.set_title("Monthly return per +100bp in the 10-yr G-Sec (controlling for the market)"); ax.grid(axis="y", visible=False)
save(fig, "rate_factor")

# 4. housing cycle
hc = pd.read_csv(V2 / "housing_cycle.csv", index_col=0, parse_dates=True)
fig, (a1, a2) = plt.subplots(1, 2, figsize=(11, 3.2))
a1.plot(hc.index, hc["nominal_idx"] / hc["nominal_idx"].iloc[0] * 100, color=INK, lw=2, label="In rupees")
a1.plot(hc.index, hc["real_idx"] / hc["real_idx"].iloc[0] * 100, color="#8E9AAF", lw=2, label="After inflation")
a1.set_title("House prices in India (BIS index, 2009 = 100)"); a1.legend(frameon=False, fontsize=8.5)
a2.plot(hc.index, hc["realty_idx_yoy"], color="#D9481C", lw=1.6, label="Real-estate shares (Nifty Realty)")
a2.plot(hc.index, hc["nominal_yoy"], color=INK, lw=2.2, label="House prices (BIS)")
a2.axhline(0, color=MUTE, lw=0.7); a2.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1, decimals=0))
_rho = N["Housing"]["Correlation: realty YoY vs house-price YoY (same quarter)"]
a2.text(0.99, 0.97, f"correlation = {_rho:.2f}", transform=a2.transAxes, ha="right", va="top", fontsize=9.5, color=INK, fontweight="semibold")
a2.set_title("Change over the past year: shares vs house prices"); a2.legend(frameon=False, fontsize=8.5, loc="upper left")
fig.tight_layout(); save(fig, "housing")

# 5. lens comparison + implied
cos = ["DLF", "GPL", "PML"]; NM = {"DLF": "DLF", "GPL": "Godrej Properties", "PML": "Phoenix Mills"}
fig, ax = plt.subplots(figsize=(9, 3.4))
x = np.arange(3); w = 0.2
vals = {"Lens A (large-cap β)": [N[c]["DCF"]["Intrinsic value per share (Rs)"] for c in cos],
        "Lens B (industry β)": [N[c]["lensB"]["vps"] for c in cos],
        "Bull + lens B": [N["SC"]["scenarios"][c]["bull_lensB"] for c in cos],
        "Market price": [N[c]["DCF"]["Current market price (Rs)"] for c in cos]}
colors = ["#C9CDD2", "#8E9AAF", "#1F3A5F", INK]
for i, (k, v) in enumerate(vals.items()):
    ax.bar(x + (i - 1.5) * w, v, w, color=colors[i], label=k)
    for xi, vi in zip(x + (i - 1.5) * w, v):
        ax.text(xi, vi + 30, f"{vi:,.0f}", ha="center", fontsize=7.5)
ax.set_xticks(x); ax.set_xticklabels([NM[c] for c in cos]); ax.legend(frameon=False, fontsize=8, ncol=4, loc="upper left")
ax.set_title("DCF value per share under two cost-of-capital lenses vs price (₹)"); ax.set_ylim(0, max(max(v) for v in vals.values()) * 1.18)
save(fig, "lens_compare")

# 6. implied perpetual growth vs nominal GDP
imp = N["SC"]["implied"]
fig, ax = plt.subplots(figsize=(7, 3))
ax.bar([NM[c] for c in cos], [imp[c]["terminal_g"] for c in cos], color=[C[c] for c in cos])
for i, c in enumerate(cos):
    ax.text(i, imp[c]["terminal_g"] + 0.003, f"{imp[c]['terminal_g']:.1%}", ha="center", fontsize=9)
ax.axhline(N["Inputs"]["Terminal growth rate (nominal, Rs)"], color=INK, ls=":", lw=1.2); ax.text(2.48, 0.055, "our base case:\n5.5% for ever", ha="left", va="center", fontsize=9, color=INK)
ax.axhline(0.105, color=MUTE, ls="--", lw=1); ax.text(2.48, 0.105, "India's GDP growth\nin rupees ≈ 10–11%", ha="left", va="center", fontsize=9, color=MUTE)
ax.set_xlim(-0.5, 3.25)
ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1, decimals=0)); ax.set_ylim(0, 0.15)
ax.set_title("Growth for ever that today's price needs (other DCF inputs held fixed)")
save(fig, "implied_growth")

# 7. cap rates
cap = N["Cap"]
labs = ["Phoenix (EBITDA / EV)"] + [r[0].split(" (")[0] for r in cap["reits"]] + ["10-yr G-Sec"]
vals_ = [cap["yield"]] + [r[3] for r in cap["reits"]] + [N["Inputs"]["India 10-yr G-Sec yield"]]
fig, ax = plt.subplots(figsize=(8, 3))
ax.barh(labs[::-1], vals_[::-1], color=["#C9CDD2"] + ["#8E9AAF"] * 4 + [C["PML"]])
for i, v in enumerate(vals_[::-1]):
    ax.text(v + 0.001, i, f"{v:.1%}", va="center", fontsize=8.5)
ax.xaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1, decimals=0)); ax.grid(axis="y", visible=False)
ax.set_title("Yield investors accept: Phoenix vs listed REITs vs government bond")
save(fig, "cap_rates")

# 8. industry benchmark bars (beta & ROE)
ib = N["Industry"]
fig, (a1, a2, a3) = plt.subplots(1, 3, figsize=(11, 2.9))
for ax, key, title, fmt in [(a1, "Levered beta (industry avg)", "Beta", "x"), (a2, "ROE", "ROE", "pct"), (a3, "Trailing P/E (aggregate)", "Trailing P/E", "x")]:
    v = ib[key]; labs_ = ["India RE dev\n(156 firms)", "DLF", "Godrej", "Phoenix"]; vv = [v[0], v[2], v[3], v[4]]
    ax.bar(labs_, vv, color=["#C9CDD2", C["DLF"], C["GPL"], C["PML"]]); ax.set_title(title); ax.tick_params(axis="x", labelsize=8)
    if fmt == "pct": ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1, decimals=0))
fig.tight_layout(); save(fig, "industry_bench")
print("v2 charts done")

# 9. DLF NAV bridge and Phoenix NAV vs price
nav = N["NAV"]
fig, (a1, a2) = plt.subplots(1, 2, figsize=(11.5, 3.6), gridspec_kw={"width_ratios": [1.4, 1]})
parts = [("Office arm DCCDL\n(DLF's 66.7%)", nav["dccdl_stake"]), ("Profit on homes\nsold in next 5 yrs", nav["dlf_res_pv"]), ("Net cash", nav["dlf_netcash"]),
         ("What is left:\nother land", nav["dlf_land"])]
cum = 0
for i, (lab, v) in enumerate(parts):
    col = "#D9481C" if i == 3 else C["DLF"]
    a1.bar(i, v, bottom=cum, color=col, alpha=0.9 if i < 3 else 0.6); a1.text(i, cum + v / 2, f"₹{v/1000:,.0f}k cr", ha="center", va="center", fontsize=8.5, color="white")
    cum += v
a1.bar(4, nav["dlf_mcap"], color=INK); a1.text(4, nav["dlf_mcap"] / 2, f"₹{nav['dlf_mcap']/1000:,.0f}k cr", ha="center", va="center", fontsize=8.5, color="white")
a1.set_xticks(range(5)); a1.set_xticklabels([p[0] for p in parts] + ["Market value\nof DLF"], fontsize=8)
a1.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v/1000:,.0f}k"))
a1.set_title(f"DLF (₹ crore): {nav['dlf_land']/nav['dlf_mcap']:.0%} of market value is land with no project planned")
labs_ = ["Our asset\nvalue", "ICICI Securities\nasset value", "Broker target\n(median)", "Share\nprice"]
vals_ = [nav["pml_nav_ps"], 1287, 2200, N["PML"]["DCF"]["Current market price (Rs)"]]
a2.bar(labs_, vals_, color=["#8E9AAF", "#C9CDD2", "#D9481C", INK])
for i, v in enumerate(vals_):
    a2.text(i, v + 30, f"₹{v:,.0f}", ha="center", fontsize=8.5)
a2.tick_params(axis="x", labelsize=8); a2.set_title("Phoenix (₹ per share): asset value vs price")
fig.tight_layout(); save(fig, "nav_bridge")

# 10. our values vs broker targets vs price
fig, ax = plt.subplots(figsize=(9.5, 3.3))
cos_ = ["DLF", "GPL", "PML"]; x = np.arange(3); w = 0.2
bm_ = {r[0]: r[1] for r in N["Brokers"] if r[0] in ("DLF Ltd", "Godrej Properties", "Phoenix Mills")}
series_ = [("Our DCF (lens A)", [N[c]["DCF"]["Intrinsic value per share (Rs)"] for c in cos_], "#C9CDD2"),
           ("Our NAV / embedded-profit", [nav["dlf_nav_ps"], nav["gpl_emb_ps"], nav["pml_nav_ps"]], "#8E9AAF"),
           ("Broker median target", [bm_["DLF Ltd"], bm_["Godrej Properties"], bm_["Phoenix Mills"]], "#D9481C"),
           ("Market price", [N[c]["DCF"]["Current market price (Rs)"] for c in cos_], INK)]
for i, (lab, v, col) in enumerate(series_):
    ax.bar(x + (i - 1.5) * w, v, w, color=col, label=lab)
    for xi, vi in zip(x + (i - 1.5) * w, v):
        ax.text(xi, vi + 30, f"{vi:,.0f}", ha="center", fontsize=7.5)
ax.set_xticks(x); ax.set_xticklabels(["DLF", "Godrej Properties", "Phoenix Mills"]); ax.legend(frameon=False, fontsize=8, ncol=4, loc="upper left")
ax.set_ylim(0, 3200); ax.set_title("Textbook DCF vs practitioner NAV vs the sell-side vs the market (₹/share)")
save(fig, "practitioner_vs_textbook")
print("v3 charts done")

# ---------------------------------------------------------------- v4: event study, survivorship, REIT spread
EV = json.loads((V2 / "events.json").read_text())
mac = [r for r in EV["macro"] if r.get("REALTY") or r.get("DLF")]
SHORT = {"Lehman": "Lehman", "Demonetisation": "Demonet-\nisation", "RERA": "RERA\nin force", "GST": "GST", "Jaypee": "Jaypee\ninsolvency", "IL&FS": "IL&FS /\nDHFL",
         "First REIT": "Embassy\nREIT lists", "Supreme Court": "Amrapali\nruling", "COVID": "COVID\nlockdown", "Mindspace": "Mindspace\nREIT", "Maharashtra": "Mah. stamp\nduty cut",
         "Brookfield": "Brookfield\nREIT", "RBI off-cycle": "RBI hike\n(off-cycle)", "Nexus": "Nexus\nREIT", "RBI first": "RBI first\ncut", "RBI 50bp": "RBI 50bp\ncut", "RBI rate hike": "RBI hike\nto 5.5%"}
def short(e):
    for k, v in SHORT.items():
        if e.startswith(k):
            return v
    return e[:12]
lab = [short(r["event"]) + f"\n{r['date'][:7]}" for r in mac]
fig, ax = plt.subplots(figsize=(11, 3.6))
x = np.arange(len(mac)); w = 0.26
for j, (s, col, nm) in enumerate([("DLF", C["DLF"], "DLF"), ("GPL", C["GPL"], "Godrej"), ("PML", C["PML"], "Phoenix")]):
    v = [((r.get(s) or {}).get("ann") or 0) * 100 for r in mac]
    ax.bar(x + (j - 1) * w, v, w, color=col, label=nm)
    tt = [((r.get(s) or {}).get("ann_t") or 0) for r in mac]
    for xi, vi, ti in zip(x, v, tt):
        if abs(ti) >= 1.96:
            ax.text(xi + (j - 1) * w, vi + (0.6 if vi >= 0 else -1.6), "*", ha="center", fontsize=11, color=INK)
ax.axhline(0, color=MUTE, lw=0.8); ax.set_xticks(x); ax.set_xticklabels(lab, fontsize=7, rotation=0)
ax.set_ylabel("extra move over 3 days, %"); ax.legend(frameon=False, fontsize=8, ncol=3, loc="upper right")
ax.set_title("Share-price move over 3 days beyond what the market explains, around 17 events   (* = statistically significant)")
save(fig, "event_macro")

sv = pd.read_csv(V2 / "survivorship_index.csv", index_col=0, parse_dates=True)
ry = pd.read_csv(V2 / "reit_yields.csv", index_col=0, parse_dates=True)
fig, (a1, a2) = plt.subplots(1, 2, figsize=(11, 3.3))
for k, col, nm_ in [("Survivors (EW)", C["DLF"], "Developers still standing"), ("Failed / stressed (EW)", "#D9481C", "Developers that failed"), ("All developers (EW)", C["IDX"], "All developers")]:
    a1.plot(sv.index, sv[k] * 100, color=col, lw=2 if "All" not in k else 1.3, ls="-" if "All" not in k else "--", label=nm_)
a1.set_yscale("log"); a1.set_title("₹100 invested in Jan 2008: survivors vs failed developers (log scale)", fontsize=9.5)
a1.legend(frameon=False, fontsize=7.5, loc="lower left")
for k, col in [("EMBASSY", C["DLF"]), ("MINDSPACE", C["IDX"]), ("BIRET", C["GPL"]), ("NEXUS", C["PML"])]:
    if k in ry:
        a2.plot(ry.index, ry[k] * 100, color=col, lw=1.4, label=k.title() if k != "BIRET" else "Brookfield")
a2.plot(ry.index, ry["gsec"] * 100, color=INK, lw=1.8, ls="--", label="10-yr G-Sec")
a2.set_title("Yield paid by listed REITs vs the 10-year government bond, %", fontsize=9.5); a2.legend(frameon=False, fontsize=7.5, ncol=2, loc="upper left")
save(fig, "survivors_reit")

# ---------------------------------------------------------------- v5: industry cycle and company vs industry
import importlib.util as _ilu
_sp = _ilu.spec_from_file_location("industry_inputs", ROOT / "scripts/industry_inputs.py"); IND = _ilu.module_from_spec(_sp); _sp.loader.exec_module(IND)
yrs = sorted(IND.RESI)
fig, (a1, a2) = plt.subplots(1, 2, figsize=(11, 3.4), gridspec_kw={"width_ratios": [1.6, 1]})
x = np.arange(len(yrs)); w = 0.4
sales = [IND.RESI[y][0] for y in yrs]; lau = [IND.RESI[y][1] if IND.RESI[y][1] is not None else np.nan for y in yrs]
a1.bar(x - w / 2, sales, w, color=C["DLF"], label="Sales")
a1.bar(x + w / 2, lau, w, color=C["GPL"], label="Launches")
uns = [(i, IND.RESI[y][2]) for i, y in enumerate(yrs) if IND.RESI[y][2] is not None]
a1b = a1.twinx(); a1b.plot([u[0] for u in uns], [u[1] for u in uns], "o-", color=C["PML"], lw=1.6, label="Unsold stock (rhs)")
a1b.set_ylim(0, 9); a1b.spines["right"].set_visible(True); a1b.grid(False); a1b.tick_params(labelsize=8)
a1.set_ylim(0, 6.6); a1.set_xticks(x); a1.set_xticklabels(["'" + str(y)[2:] for y in yrs], fontsize=8); a1.set_ylabel("lakh units")
a1.set_title("Top 7 cities (ANAROCK): sales, launches, unsold stock", fontsize=9.5)
h1, l1 = a1.get_legend_handles_labels(); h2, l2 = a1b.get_legend_handles_labels(); a1.legend(h1 + h2, l1 + l2, frameon=False, fontsize=7.5, loc="upper left", ncol=3)
labs = ["Industry\nsales value", "DLF\nbookings", "Godrej\nbookings"]
vals = [IND.RESI_VALUE[2025] / IND.RESI_VALUE[2024] - 1, IND.BOOKINGS["DLF"]["FY26"] / IND.BOOKINGS["DLF"]["FY25"] - 1, IND.BOOKINGS["GPL"]["FY26"] / IND.BOOKINGS["GPL"]["FY25"] - 1]
a2.bar(labs, [v * 100 for v in vals], color=[C["IDX"], C["DLF"], C["GPL"]], width=0.55)
for i, v in enumerate(vals):
    a2.text(i, v * 100 + 0.6 if v >= 0 else 0.6, f"{v:+.0%}", ha="center", fontsize=9, color=INK)
a2.axhline(0, color=MUTE, lw=0.8); a2.set_ylabel("growth, %"); a2.set_title("Latest year growth", fontsize=9.5)
save(fig, "industry_cycle")

# ---------------------------------------------------------------- v6: conclusion chart — every method as % of price
RVc = {r[0]: r for r in N["RelVal"]}; medc = N["RelStats"]["Median"]
NMc = {"DLF": "DLF Ltd", "GPL": "Godrej Properties", "PML": "Phoenix Mills"}
BKc = {r[0]: r[1] for r in N["Brokers"] if r[0] in NMc.values()}
navc = {"DLF": N["NAV"]["dlf_nav_ps"], "GPL": N["NAV"]["gpl_emb_ps"], "PML": N["NAV"]["pml_nav_ps"]}
methods = ["Our DCF\n(our beta)", "Our DCF\n(industry beta)", "Value at peer\nmedian P/E", "Brokers' asset\nmethod (our rebuild)", "Broker target\nprices (median)"]
fig, ax = plt.subplots(figsize=(11, 4.2))
x = np.arange(len(methods)); w = 0.26
for j, (c, col, nm) in enumerate([("DLF", C["DLF"], "DLF"), ("GPL", C["GPL"], "Godrej"), ("PML", C["PML"], "Phoenix")]):
    px_ = N[c]["DCF"]["Current market price (Rs)"]
    vals = [N[c]["DCF"]["Intrinsic value per share (Rs)"], N[c]["lensB"]["vps"], px_ * medc[0] / RVc[NMc[c]][12], navc[c], BKc[NMc[c]]]
    pcts = [v / px_ * 100 for v in vals]
    ax.bar(x + (j - 1) * w, pcts, w, color=col, label=nm)
    for xi, v in zip(x, pcts):
        ax.text(xi + (j - 1) * w, v + 2, f"{v:.0f}", ha="center", fontsize=8, color=INK)
ax.axhline(100, color=INK, lw=1.4, ls="--"); ax.text(-0.45, 103, "share price = 100", ha="left", fontsize=9, color=INK); ax.set_ylim(0, max(150, ax.get_ylim()[1] * 1.08))
ax.set_xticks(x); ax.set_xticklabels(methods, fontsize=10); ax.set_ylabel("value as % of share price")
ax.legend(frameon=False, fontsize=9, ncol=3, loc="upper left")
ax.set_title("Each method's value as a percentage of today's share price", fontsize=11)
save(fig, "conclusion_methods")


# ---------------------------------------------------------------- v7: Monte Carlo redrawn in the deck palette, plain labels
MCD = ROOT / "data/processed"
_mcdir = next((d for d in [MCD, MCD / "v2"] if (d / "mc_DLF_A.npy").exists()), None)
if _mcdir is not None:
    fig, axs = plt.subplots(1, 3, figsize=(12, 3.3))
    for ax, co in zip(axs, ["DLF", "GPL", "PML"]):
        price_ = N[co]["DCF"]["Current market price (Rs)"]
        for lens, alpha, lab_ in [("A", 0.9, "With our beta"), ("B", 0.4, "With the industry beta")]:
            v = np.load(_mcdir / f"mc_{co}_{lens}.npy"); hi = np.percentile(v, 99)
            ax.hist(v[v <= hi], bins=60, color=C[co] if co != "PML" else "#5E6B80", alpha=alpha, label=lab_)
        ax.axvline(price_, color=INK, ls="--", lw=1.4); ax.text(price_, ax.get_ylim()[1] * 0.95, f" share price\n ₹{price_:,.0f}", fontsize=8.5, va="top")
        pa, pb = N["MC"][co]["A"]["prob_above_price"], N["MC"][co]["B"]["prob_above_price"]
        ax.set_title(f"{NM[co]}: value above price in {pa:.0%} / {pb:.0%} of runs", fontsize=10)
        ax.set_yticks([]); ax.grid(axis="y", visible=False); ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda x, _: f"₹{x:,.0f}"))
        ax.set_xlim(right=max(ax.get_xlim()[1], price_ * 1.18)); ax.xaxis.set_major_locator(matplotlib.ticker.MaxNLocator(5))
    axs[0].legend(frameon=False, fontsize=8, loc="center right")
    fig.tight_layout(); save(fig, "monte_carlo")

# ---------------------------------------------------------------- v8: real estate vs other Indian sectors (Damodaran, Jan 2026)
_DD = ROOT / "data/raw/damodaran"
_pe = pd.read_excel(_DD / "peIndia.xls", sheet_name="Industry Averages", header=7).set_index("Industry Name")
_fg = pd.read_excel(_DD / "fundgrEBIndia.xls", sheet_name="Industry Averages", header=7).set_index("Industry Name")
_wc = pd.read_excel(_DD / "waccIndia.xls", sheet_name="Industry Averages", header=18).set_index("Industry Name")
sec = pd.DataFrame({"n": _pe["Number of firms"], "pe": _pe["Aggregate Mkt Cap/ Net Income (all firms)"], "roc": _fg["ROC"], "wacc": _wc.iloc[:, -1]}).dropna()
sec = sec[(sec.n >= 15) & ~sec.index.str.startswith("Total")]
sec["spread"] = sec.roc - sec.wacc
mkt_pe = float(_pe.loc["Total Market", "Aggregate Mkt Cap/ Net Income (all firms)"])
sec.to_csv(V2 / "sector_compare.csv")
fig, ax = plt.subplots(figsize=(10, 4.2))
plot = sec[(sec.pe < 200) & (sec.spread.between(-0.15, 0.3))]
re_ = plot.index.str.startswith("Real Estate")
ax.scatter(plot.spread[~re_] * 100, plot.pe[~re_], s=34, color="#C3C7CC", zorder=2, label="Other Indian sectors (Damodaran, Jan 2026)")
ax.scatter(plot.spread[re_] * 100, plot.pe[re_], s=60, color="#D9481C", zorder=3, label="Real-estate sectors")
for nm, r in plot[re_].iterrows():
    ax.annotate(nm.replace("Real Estate ", "Real estate "), (r.spread * 100, r.pe), xytext=(6, 4), textcoords="offset points", fontsize=8, color="#D9481C")
for nm, r in plot.loc[[k for k in ["Computer Services", "Household Products", "Hospitals/Healthcare Facilities", "Drugs (Pharmaceutical)", "Power", "Electrical Equipment"] if k in plot.index]].iterrows():
    ax.annotate(nm.split(" (")[0].split("/")[0], (r.spread * 100, r.pe), xytext=(5, -9), textcoords="offset points", fontsize=7.5, color=MUTE)
RVc2 = {r[0]: r for r in N["RelVal"]}
for c, nm_ in [("DLF", "DLF Ltd"), ("GPL", "Godrej Properties"), ("PML", "Phoenix Mills")]:
    roic = N[c]["ROIC = NOPAT / avg invested capital"][3]; wacc_ = N[c]["W WACC"]; pe_ = RVc2[nm_][12]
    ax.scatter((roic - wacc_) * 100, pe_, s=70, marker="D", color=C[c] if c != "PML" else "#5E6B80", zorder=4)
    ax.annotate(nm_.split(" ")[0], ((roic - wacc_) * 100, pe_), xytext=(6, -3), textcoords="offset points", fontsize=8.5, color=INK, fontweight="semibold")
ax.axvline(0, color=INK, lw=0.9); ax.axhline(mkt_pe, color=INK, lw=0.9, ls="--")
ax.text(ax.get_xlim()[1], mkt_pe, f" whole market P/E {mkt_pe:.0f}", va="bottom", ha="right", fontsize=8.5, color=INK)
ax.text(0.3, ax.get_ylim()[1] * 0.97, "earns more than its cost of capital →", fontsize=8.5, color=INK, va="top")
ax.text(-0.3, ax.get_ylim()[1] * 0.97, "← earns less", fontsize=8.5, color=INK, va="top", ha="right")
ax.set_xlabel("return on capital minus cost of capital, percentage points"); ax.set_ylabel("price ÷ earnings (P/E)")
ax.legend(frameon=False, fontsize=8, loc="center right")
ax.set_title("Indian sectors: what investors pay (P/E) vs what the business earns above its cost of capital")
save(fig, "sector_compare")
print("sector chart done", round(mkt_pe, 1))
