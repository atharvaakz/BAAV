"""Flowcharts and mind maps for the teaching script (Graphviz → PNG).

Visual grammar: black boxes = main chain; white boxes = inputs/steps; grey boxes = where a term is used elsewhere;
vermilion = results. Dashed arrows = 'is used in'.
"""
import json
import pathlib
import graphviz

ROOT = pathlib.Path(__file__).resolve().parents[1]
OUT = ROOT / "reports/charts/teach"; OUT.mkdir(parents=True, exist_ok=True)
N = json.loads((ROOT / "data/processed/numbers.json").read_text())
D, G, P, I = N["DLF"], N["GPL"], N["PML"], N["Inputs"]
pc = lambda x, d=1: f"{x * 100:.{d}f}%"
INK, SIG, GREY, PAPER = "#111418", "#D9481C", "#6E737A", "#F1F2F3"
FONT = "Arial"


def G_(name, rankdir="TB", **kw):
    g = graphviz.Digraph(name, format="png")
    g.attr(rankdir=rankdir, dpi="200", bgcolor="white", nodesep="0.25", ranksep="0.35", fontname=FONT, **kw)
    g.attr("node", shape="box", fontname=FONT, fontsize="11", margin="0.12,0.06", penwidth="1.0", color=INK)
    g.attr("edge", color=INK, arrowsize="0.7", fontname=FONT, fontsize="9")
    return g


def main(g, n, label):
    g.node(n, label, style="filled", fillcolor=INK, fontcolor="white")


def step(g, n, label):
    g.node(n, label, style="filled", fillcolor="white")


def use(g, n, label):
    g.node(n, label, style="filled", fillcolor=PAPER, color=GREY, fontcolor=INK, fontsize="10")


def res(g, n, label):
    g.node(n, label, style="filled", fillcolor=SIG, color=SIG, fontcolor="white")


def link(g, a, b, label=None):
    g.edge(a, b, style="dashed", color=GREY, label=label or "", arrowhead="open")


def render(g, name):
    g.render(filename=name, directory=str(OUT), cleanup=True)


# ------------------------------------------------------------------ 1. Income statement, top down, with side branches
g = G_("income", rankdir="TB")
g.attr(ranksep="0.22", nodesep="0.18", newrank="true")
chain = [("rev", "Revenue (sales)"), ("cogs", "− Cost of revenue (land, construction)"), ("gp", "= Gross profit"),
         ("opex", "− Employee and other expenses"), ("ebitda", "= EBITDA"), ("da", "− Depreciation and amortisation"),
         ("ebit", "= Operating profit (core EBIT)"), ("oth", "+ Other income (interest on cash, one-offs)"),
         ("fin", "− Finance cost (interest expensed)"), ("pbt", "= Profit before tax"), ("tax", "− Tax (rate 25.17%)"),
         ("jv", "+ Share of joint-venture profit (DLF: DCCDL)"), ("pat", "= Profit after tax"), ("mi", "− Minority share"),
         ("pato", "= Profit to owners"), ("eps", "÷ Number of shares = Earnings per share (EPS)")]
for n, l in chain:
    (main if (l.startswith("=") or n == "rev") else step)(g, n, l)
for (a, _), (b, _) in zip(chain, chain[1:]):
    g.edge(a, b, weight="20")
U = [("rev", "u_rev", "Used in: revenue growth (forecast) · asset turnover = sales ÷ assets (DuPont) · reinvestment = Δrevenue ÷ sales-to-capital (DCF)"),
     ("gp", "u_gp", "Used in: gross margin"),
     ("ebitda", "u_eb", "Used in: EV/EBITDA multiple (peers) · cap rate = EBITDA ÷ value (Phoenix vs REITs; DCCDL in NAV)"),
     ("ebit", "u_ebit", "Used in: operating margin (forecast driver) · NOPAT = EBIT × (1 − t) → FCFF, ROIC, EVA · interest cover → credit rating → cost of debt"),
     ("oth", "u_oth", "Removed in the recast: not part of the core business (cash added separately in the bridge)"),
     ("fin", "u_fin", "Interest actually paid (cash flow statement) used for interest cover, because most interest is added to inventory"),
     ("tax", "u_tax", "Tax rate also used in: NOPAT · after-tax cost of debt · unlevering and relevering beta (Hamada)"),
     ("jv", "u_jv", "DCCDL valued separately and added once in the equity bridge"),
     ("pat", "u_pat", "Used in: ROE = PAT ÷ equity · net margin (DuPont) · operating cash flow ÷ PAT (earnings quality)"),
     ("mi", "u_mi", "Minority share of value deducted in the equity bridge (Phoenix ≈ 21%)"),
     ("pato", "u_pato", "Used in: residual income = PAT − Ke × book equity"),
     ("eps", "u_eps", "Used in: P/E = price ÷ EPS → value at peer-median P/E")]
for src, n, l in U:
    use(g, n, l.replace(" · ", "\n")); g.edge(src, n, style="dashed", color=GREY, arrowhead="open", constraint="false")
    with g.subgraph() as s_:
        s_.attr(rank="same"); s_.node(src); s_.node(n)
render(g, "income_flow")

# ------------------------------------------------------------------ 2. Balance sheet → invested capital
g = G_("ic", rankdir="LR")
for n, l in [("eq", "Shareholders' equity"), ("debt", "+ Debt (incl. leases)"), ("mi", "+ Minority interest"), ("cash", "− Cash and liquid\ninvestments"), ("jvi", "− Investments in\njoint ventures")]:
    step(g, n, l)
main(g, "noa", "= Invested capital\n(net operating assets)")
for n in ["eq", "debt", "mi", "cash", "jvi"]:
    g.edge(n, "noa")
for n, l in [("roic", "ROIC = NOPAT ÷ invested capital"), ("rir", "Reinvestment rate =\nchange in invested capital ÷ NOPAT"), ("eva", "EVA = (ROIC − WACC) × invested capital"), ("s2c", "Sales-to-capital =\nΔrevenue ÷ Δinvested capital")]:
    use(g, n, l); link(g, "noa", n)
render(g, "invested_capital")

# ------------------------------------------------------------------ 3. Mind map: value drivers
g = graphviz.Graph("drivers", engine="twopi", format="png")
g.attr(dpi="200", overlap="false", ranksep="1.6", fontname=FONT, root="eq")
g.attr("node", shape="box", fontname=FONT, fontsize="11", style="filled", fillcolor="white", color=INK, margin="0.12,0.06")
g.attr("edge", color=GREY)
g.node("eq", "EQUITY VALUE", fillcolor=INK, fontcolor="white", fontsize="13")
DR = {"Land bank": ["held at old cost", "residual land value (NAV)", "real option on future projects"],
      "Pre-sales & advances": ["revenue booked on completion", "customers fund construction", "sales-to-capital = 2"],
      "Rental assets": ["DCCDL offices (DLF)", "Phoenix malls", "yield vs REITs and bonds"],
      "Cost of capital": ["beta (bottom-up)", "risk-free rate", "equity risk premium", "WACC"],
      "Regulation (RERA)": ["70% of collections in escrow", "disclosure", "delivery record"],
      "Cycle & credit": ["interest rates", "NBFC lending", "housing demand"]}
for i, (k, subs) in enumerate(DR.items()):
    kid = f"k{i}"; g.node(kid, k, fillcolor=SIG, color=SIG, fontcolor="white"); g.edge("eq", kid, penwidth="2", color=INK)
    for j, s_ in enumerate(subs):
        sid = f"{kid}_{j}"; g.node(sid, s_, fillcolor=PAPER, color=GREY, fontsize="10"); g.edge(kid, sid)
g.render(filename="mind_drivers", directory=str(OUT), cleanup=True)

# ------------------------------------------------------------------ 4. Mind map: course modules → where used
g = graphviz.Graph("course", engine="twopi", format="png")
g.attr(dpi="200", overlap="false", ranksep="1.5", fontname=FONT, root="c")
g.attr("node", shape="box", fontname=FONT, fontsize="11", style="filled", fillcolor="white", color=INK, margin="0.12,0.06")
g.attr("edge", color=GREY)
g.node("c", "BAV COURSE\n→ OUR PROJECT", fillcolor=INK, fontcolor="white")
CM = {"M2 Strategy": ["Porter's five forces", "BCG matrix", "value chain → sales-to-capital"], "M3 Accounting analysis": ["revenue on completion", "capitalised interest", "JV one-line"],
      "M4 Recasting": ["core EBIT", "NOPAT", "invested capital"], "M5 Financial analysis": ["ratios", "DuPont", "EVA"],
      "M6 Cost of capital": ["CAPM", "bottom-up beta", "synthetic rating", "WACC"], "M7 Valuation": ["FCFF DCF", "growth & reinvestment", "terminal value", "reverse DCF"],
      "M8 Relative valuation": ["peer P/E, P/B", "4-step process"], "M9 Loose ends": ["minority interest", "cross-holdings (DCCDL)", "liquidity"]}
for i, (k, subs) in enumerate(CM.items()):
    kid = f"m{i}"; g.node(kid, k, fillcolor=SIG, color=SIG, fontcolor="white"); g.edge("c", kid, penwidth="2", color=INK)
    for j, s_ in enumerate(subs):
        sid = f"{kid}_{j}"; g.node(sid, s_, fillcolor=PAPER, color=GREY, fontsize="10"); g.edge(kid, sid)
g.render(filename="mind_course", directory=str(OUT), cleanup=True)

# ------------------------------------------------------------------ 5. Beta flowchart
g = G_("beta")
step(g, "ret", "Monthly returns, 5 years:\n12 developers and the Nifty 50")
step(g, "reg", "Regression: share return on market return\nslope = levered beta")
step(g, "unl", "Unlever each one (Hamada):\nβU = βL ÷ [1 + (1 − t) × D/E]")
step(g, "med", f"Median of the 12 unlevered betas\n= {N['BU_median']:.2f}")
res(g, "dlf", f"DLF: relever with its D/E\n= {D['W Beta used']:.2f}")
res(g, "gpl", f"Godrej: relever with its D/E\n= {G['W Beta used']:.2f}")
step(g, "pml0", "Phoenix is a landlord, not a developer:\nuse its own regression beta")
res(g, "pml", f"Blume: 0.67 × βraw + 0.33\n= {P['W Beta used']:.2f}")
use(g, "dam", "Damodaran industry beta (156 firms):\nlower, thin trading → second version only")
g.edge("ret", "reg"); g.edge("reg", "unl"); g.edge("unl", "med"); g.edge("med", "dlf"); g.edge("med", "gpl"); g.edge("reg", "pml0"); g.edge("pml0", "pml"); link(g, "med", "dam", "compare")
render(g, "flow_beta")

# ------------------------------------------------------------------ 6. WACC build-up tree
g = G_("wacc")
step(g, "gsec", f"10-yr G-Sec {pc(I['India 10-yr G-Sec yield'],2)}"); step(g, "ds", f"− India default spread {pc(I['India sovereign default spread (Baa3)'],2)}")
main(g, "rf", f"Risk-free rate {pc(I['Rupee risk-free rate = G-Sec − default spread'],2)}")
step(g, "mat", f"Mature market premium {pc(I['Mature market ERP'],2)}"); step(g, "crp", f"+ India country premium {pc(I['India country risk premium (CRP)'],2)}")
main(g, "erp", f"Equity risk premium {pc(I['India total ERP = mature ERP + CRP'],2)}")
step(g, "beta", "Beta (previous chart)")
main(g, "ke", "Cost of equity\nKe = Rf + β × ERP")
step(g, "cov", "Interest cover\n(EBIT ÷ interest paid)"); step(g, "rat", "Synthetic rating\n→ company spread")
main(g, "kd", "Cost of debt\nKd = Rf + country + company spread")
step(g, "tx", "× (1 − tax 25.17%)")
step(g, "w", "Weights at market value:\nE/(D+E), D/(D+E)")
res(g, "wacc", f"WACC\nDLF {pc(D['W WACC'])} · Godrej {pc(G['W WACC'])} · Phoenix {pc(P['W WACC'])}")
for a, b in [("gsec", "rf"), ("ds", "rf"), ("mat", "erp"), ("crp", "erp"), ("rf", "ke"), ("erp", "ke"), ("beta", "ke"), ("cov", "rat"), ("rat", "kd"), ("rf", "kd"), ("kd", "tx"), ("ke", "wacc"), ("tx", "wacc"), ("w", "wacc")]:
    g.edge(a, b)
render(g, "flow_wacc")

# ------------------------------------------------------------------ 7. Growth decision flowchart
g = G_("growth")
step(g, "a", "Measure FY26 reinvestment rate and ROIC")
g.node("q", "Is growth = reinvestment rate × ROIC\nmeaningful?", shape="diamond", style="filled", fillcolor="white", fontsize="10")
res(g, "pml", "Phoenix: 58% × 10.6% ≈ 6%\nconsistent with guidance → use as check")
step(g, "dev", "DLF: reinvestment negative (advances fund it)\nGodrej: ROIC ≈ 0 → formula fails")
step(g, "fc", "Forecast revenue from sales already made\n(advances 2.9x DLF, 7.8x Godrej revenue),\nguidance, H1 FY27 results")
step(g, "re", "Reinvestment each year =\nΔrevenue ÷ sales-to-capital")
step(g, "fade", "Years 6–10: growth falls in equal steps to 5.5%")
res(g, "st", "Stable phase: growth 5.5%,\nreinvestment = 5.5% ÷ 15% = 36.7%")
g.edge("a", "q"); g.edge("q", "pml", label="yes"); g.edge("q", "dev", label="no"); g.edge("dev", "fc"); g.edge("pml", "fc", label="also forecast\nmall by mall")
g.edge("fc", "re"); g.edge("re", "fade"); g.edge("fade", "st")
render(g, "flow_growth")

# ------------------------------------------------------------------ 8. DCF pipeline
g = G_("dcf")
for n, l in [("r", "Revenue each year"), ("m", "× operating margin"), ("e", "= EBIT"), ("t", "× (1 − tax)"), ("n", "= NOPAT"), ("i", "− Reinvestment"), ("f", "= Free cash flow to the firm (FCFF)"),
             ("d", "× discount factor (WACC, mid-year)"), ("pv", "Σ present values, years 1–10"), ("tv", "+ PV of terminal value"), ("ov", "= Value of operating business"),
             ("b", "+ cash + joint ventures − debt − minority"), ("eqv", "= Equity value"), ("ps", "÷ shares = value per share")]:
    (main if l.startswith("=") else step)(g, n, l)
res(g, "cmp", "Compare with share price → reverse DCF:\nwhat growth does the price need?")
seq = ["r", "m", "e", "t", "n", "i", "f", "d", "pv", "tv", "ov", "b", "eqv", "ps", "cmp"]
for a, b in zip(seq, seq[1:]):
    g.edge(a, b)
use(g, "s2c", "Δrevenue ÷ sales-to-capital"); link(g, "s2c", "i")
use(g, "wc", "WACC: years 1–5 company rate,\nyears 6–10 move to stable rate"); link(g, "wc", "d")
use(g, "tvf", "TV = FCFF(year 11) ÷ (stable WACC − g)"); link(g, "tvf", "tv")
render(g, "flow_dcf")

# ------------------------------------------------------------------ 9. Stable phase
g = G_("stable", rankdir="LR")
step(g, "g", "Stable growth g = 5.5%\n(≤ risk-free 5.51%)"); step(g, "ronic", "Return on new capital = 15%")
main(g, "rr", "Reinvestment rate = g ÷ RONIC\n= 36.7%"); step(g, "b1", "Beta → 1 (average firm)")
main(g, "sw", "Stable WACC\n≈ Rf + 1 × ERP ≈ 12.6%"); res(g, "tv", "Terminal value =\nNOPAT₁₁ × (1 − 36.7%) ÷ (stable WACC − 5.5%)")
g.edge("g", "rr"); g.edge("ronic", "rr"); g.edge("rr", "tv"); g.edge("b1", "sw"); g.edge("sw", "tv"); g.edge("g", "tv")
render(g, "flow_stable")

# ------------------------------------------------------------------ 10. Event study
g = G_("event", rankdir="LR")
for n, l in [("w", "Estimation window:\n250 to 30 days before"), ("mm", "Market model:\nR = α + β·Rm"), ("x", "Expected return\non event days"), ("ar", "Abnormal return =\nactual − expected"),
             ("car", "Sum over 3 days\n= CAR"), ("t", "t-statistic =\nCAR ÷ (σ × √3)")]:
    step(g, n, l)
res(g, "c", "|t| ≥ 2 → unlikely\nto be chance")
for a, b in zip(["w", "mm", "x", "ar", "car", "t"], ["mm", "x", "ar", "car", "t", "c"]):
    g.edge(a, b)
render(g, "flow_event")

# ------------------------------------------------------------------ 11. Triangulation
g = G_("tri", rankdir="LR")
step(g, "dcf", "DCF (average of two betas)\nweight 50%"); step(g, "pe", "Value at peer-median P/E\nweight 25%"); step(g, "nav", "Brokers' asset-based method\nweight 25%")
main(g, "fv", "Weighted fair value"); res(g, "r", "Rating: Hold (within 15%),\nReduce (15–50% below), Sell (>50% below)")
for n in ["dcf", "pe", "nav"]:
    g.edge(n, "fv")
g.edge("fv", "r")
render(g, "flow_triangulation")

# ------------------------------------------------------------------ 12. Hypotheses map
g = graphviz.Graph("hyp", engine="twopi", format="png")
g.attr(dpi="200", overlap="false", ranksep="1.7", fontname=FONT, root="h")
g.attr("node", shape="box", fontname=FONT, fontsize="10", style="filled", color=INK, margin="0.1,0.05")
g.node("h", "12 HYPOTHESES", fillcolor=INK, fontcolor="white", fontsize="12")
HY = [("1 Prices assume above-normal growth", "S"), ("2 Big developers riskier than industry", "S"), ("3 Beta changes over time", "S"), ("4 Rising rates hurt developers", "W"),
      ("5 Shares follow house prices", "R"), ("6 Advances fund growth", "S"), ("7 Book value understates capital", "S"), ("8 Phoenix priced for growth", "S"),
      ("9 Brokers pay for land & growth", "S"), ("10 Deals move prices, profit surprises don't", "S"), ("11 Shocks temporary, failure permanent", "S"), ("12 Equity issued after run-ups", "S")]
for i, (t_, r_) in enumerate(HY):
    fill = {"S": "white", "W": PAPER, "R": SIG}[r_]; fc = "white" if r_ == "R" else INK
    g.node(f"h{i}", t_ + {"S": "\nsupported", "W": "\nweak", "R": "\nrejected"}[r_], fillcolor=fill, fontcolor=fc); g.edge("h", f"h{i}", color=GREY)
g.render(filename="mind_hypotheses", directory=str(OUT), cleanup=True)
print("diagrams:", sorted(p.name for p in OUT.glob("*.png")))
