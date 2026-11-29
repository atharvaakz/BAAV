"""Presentation v4 — standalone, fundamentals-first storyline in plain English.

The deck must stand on its own (it may be marked without the report or workbook), so every term is explained on the slide,
every chart has a title and a one-line takeaway, every slide names its sources (numbered as on the sources slide),
and the fundamentals an examiner will probe — beta, WACC, growth, ROIC, reinvestment rate, stable phase — each get a slide.
"""
import math
import pandas as pd
import pathlib
exec(open(pathlib.Path(__file__).resolve().parent / "deck_common.py").read())
from pptx.oxml.ns import qn as _qn
from lxml import etree as _et

MC, SC = N["MC"], N["SC"]; imp, scn = SC["implied"], SC["scenarios"]
RV = {r[0]: r for r in N["RelVal"]}; med = N["RelStats"]["Median"]
CAP, LC, RB, RF, HS, IB = N["Cap"], N["LongCycle"], N["RollingBeta"], N["RateFactor"], N["Housing"], N["Industry"]
E, NAV, DLY = N["EV"], N["NAV"], N["Delay"]
CO = ("DLF", "GPL", "PML"); NM = {"DLF": "DLF", "GPL": "Godrej", "PML": "Phoenix"}; NMV = {"DLF": "DLF Ltd", "GPL": "Godrej Properties", "PML": "Phoenix Mills"}
price = {c: N[c]["DCF"]["Current market price (Rs)"] for c in CO}
vA = {c: N[c]["DCF"]["Intrinsic value per share (Rs)"] for c in CO}
vB = {c: N[c]["lensB"]["vps"] for c in CO}
BKMED = {r[0]: r[1] for r in N["Brokers"] if r[0] in NMV.values()}
COL = {"DLF": NAVY, "GPL": ACC, "PML": RUST}
GLO = min(imp[c]["terminal_g"] for c in CO); GHI = max(imp[c]["terminal_g"] for c in CO)
OUT = ROOT / "reports/ProjectBaav_Group27_Presentation.pptx"
GX, GW = 0.6, 12.13

# weighted fair value (same as report)
PRAC = {"DLF": NAV["dlf_nav_ps"], "GPL": NAV["gpl_emb_ps"], "PML": NAV["pml_nav_ps"]}
FV = {}
for c in CO:
    dcf = (vA[c] + vB[c]) / 2; pe_v = price[c] * med[0] / RV[NMV[c]][12]
    FV[c] = dict(dcf=dcf, pe=pe_v, prac=PRAC[c], fv=0.5 * dcf + 0.25 * pe_v + 0.25 * PRAC[c])
    FV[c]["up"] = FV[c]["fv"] / price[c] - 1

# ---------- sources, numbered as on slide 3 ----------
SRC = [
    ("Company financial statements FY2023–FY2026, quarterly results, share prices since 2007", "Yahoo Finance (NSE data)", "Ratios, recast accounts, betas, all valuations"),
    ("DLF and Godrej Properties Annual Reports 2025-26 (audited)", "Company websites", "Checking our data; RERA escrow; land bank"),
    ("Earnings-call transcripts: DLF and Phoenix (Q4 FY26), Godrej (Q2 FY27)", "Company websites, Tijori", "Guidance, bookings, rent growth, escrow cash"),
    ("Equity risk premium, country risk, default spreads, India industry betas (Jan 2026)", "Damodaran Online (NYU Stern)", "Risk-free rate, cost of equity, industry beta"),
    ("10-year government bond yield; house-price indices", "OECD, IMF, BIS via FRED", "Risk-free rate; house prices vs share prices"),
    ("Housing sales, launches, unsold stock in the top 7 cities (2013–2025)", "ANAROCK annual reports", "Industry context, market share"),
    ("Repo rate decisions; house price index", "Reserve Bank of India", "Rate events; price trends"),
    ("Nifty 50, Nifty Realty, 4 listed REITs, 10 listed peer developers", "Yahoo Finance (NSE data)", "Market returns, peer multiples, REIT yields"),
    ("Broker target prices (Jun–Sep 2026)", "Press reports of broker notes", "Cross-check of our values"),
    ("Textbooks: Palepu, Healy & Bernard; Damodaran on Valuation", "Course texts", "Methods: recasting, ratios, DCF, beta, WACC"),
    ("Research papers on Indian real estate and markets (Tandel et al. 2025; Gandhi et al. 2019; Dutta et al. 2021; MacKinlay 1997)", "Journals and working papers", "Event-study method; delay and pre-sale effects"),
]


def S(*ids):
    return "Source: " + "; ".join(f"[{i}] {SRC[i - 1][1]}" for i in ids)


# ---------- layout helpers (Swiss grid, IBM Plex, one signal colour) ----------
def bar(s, x, y, w, h, color):
    r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    r.fill.solid(); r.fill.fore_color.rgb = rgb(color); r.line.fill.background(); r.shadow.inherit = False
    return r


STEPS = [("1", "Understand the business"), ("2", "Clean the accounts"), ("3", "Measure performance"),
         ("4", "Set the discount rate"), ("5", "Value the companies"), ("6", "Test against history")]


def tracker(s, cur):
    w = GW / 6
    bar(s, GX, 0.62, GW, 0.008, RULE)
    for i, (k, lab) in enumerate(STEPS):
        on, done = (i + 1) == cur, (i + 1) < cur
        x = GX + i * w
        if on:
            bar(s, x, 0.585, w - 0.08, 0.05, ACC)
        tb(s, x, 0.3, w - 0.05, 0.26, f"Step {k}  {lab}", 9, INK if (on or done) else "A7ABB0", BODY, on)


def slide(title, step=None, label=None, source=None):
    s = prs.slides.add_slide(BLANK)
    bg = s.background.fill; bg.solid(); bg.fore_color.rgb = rgb(BG)
    if step:
        tracker(s, step)
    elif label:
        tb(s, GX, 0.3, 9, 0.3, label, 10, ACC, MONO)
        bar(s, GX, 0.62, GW, 0.008, RULE)
    fs = 24 if len(title) <= 60 else (21 if len(title) <= 75 else 19)
    tb(s, GX, 0.76, 12.1, 0.9, title, fs, INK, HEAD)
    bar(s, GX, 7.0, GW, 0.008, RULE)
    tb(s, 12.13, 7.06, 0.6, 0.3, f"{len(prs.slides)}", 9, INK, MONO, align=PP_ALIGN.RIGHT)
    if source:
        tb(s, GX, 6.62, 6.4, 0.35, source, 8, MUTE, BODY)
    return s


def bullets(s, x, y, w, items, size=12.5, color=INK, gap=0.35):
    lines = [[("•  ", False, ACC), (t, False, color)] if isinstance(t, str) else t for t in items]
    tb(s, x, y, w, 4.5, lines, size, color, BODY)


def story(s, did, found, sowhat=None, x=9.05, y=1.7, w=3.68, h=4.8):
    """Read-aloud column: three short bullet lists."""
    bar(s, x - 0.22, y, 0.008, h, INK)
    blocks = [("What we did", did, INK), ("What we found", found, INK)] + ([("What it means", sowhat, ACC)] if sowhat else [])

    def need(items, fs):
        cpl = (w - 0.3) * 72 / (fs * 0.52)
        return 0.3 + sum(math.ceil((len(t) + 3) / cpl) for t in items) * fs * 1.35 / 72 + 0.12 * len(items) / 2 + 0.12
    fs = 12.5
    while sum(need(b, fs) for _, b, _ in blocks) > h and fs > 10:
        fs -= 0.5
    yy = y
    for lab, items, c in blocks:
        hh = need(items, fs)
        tb(s, x, yy, w, 0.26, lab, 10.5, ACC if c == ACC else INK, HEAD, True)
        tb(s, x, yy + 0.3, w, hh - 0.3, [[("•  ", False, ACC), (t, c == ACC and False, c)] for t in items], fs, c, BODY)
        yy += hh


def chart(s, name, x, y, w, title, takeaway, h=None):
    """Every chart carries a title (what it is) and a takeaway (what it tells us)."""
    tb(s, x, y, w, 0.3, title, 12, INK, HEAD, True)
    tb(s, x, y + 0.3, w, 0.3, "What it shows: " + takeaway, 10.5, ACC, BODY)
    return pic(s, name, x, y + 0.68, w=w if not h else None, h=h)


def box(s, x, y, w, h, text, fill="FFFFFF", line=INK, color=INK, size=11, bold=False):
    r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill:
        r.fill.solid(); r.fill.fore_color.rgb = rgb(fill)
    else:
        r.fill.background()
    r.line.color.rgb = rgb(line); r.line.width = Pt(0.75); r.shadow.inherit = False
    tf = r.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.06); tf.margin_top = tf.margin_bottom = Inches(0.03)
    for i, ln in enumerate(text if isinstance(text, list) else [text]):
        p_ = tf.paragraphs[0] if i == 0 else tf.add_paragraph(); p_.alignment = PP_ALIGN.CENTER
        r_ = p_.add_run(); r_.text = ln; r_.font.size = Pt(size if i == 0 else size - 1.5); r_.font.name = BODY; r_.font.bold = bold and i == 0
        r_.font.color.rgb = rgb(color if i == 0 else (MUTE if color == INK else color))
    return r


def arrow(s, x1, y1, x2, y2, color=INK, w=1.0):
    c = s.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = rgb(color); c.line.width = Pt(w)
    t = _et.SubElement(c.line._get_or_add_ln(), _qn("a:tailEnd")); t.set("type", "triangle"); t.set("w", "med"); t.set("len", "med")


def flow(s, x, y, w, h, items, gap=0.25, hi=None, size=10):
    n = len(items); bw = (w - gap * (n - 1)) / n
    for i, it in enumerate(items):
        bx = x + i * (bw + gap); on = i == hi
        box(s, bx, y, bw, h, it, fill=ACC if on else "FFFFFF", line=ACC if on else INK, color="FFFFFF" if on else INK, size=size, bold=True)
        if i < n - 1:
            arrow(s, bx + bw + 0.03, y + h / 2, bx + bw + gap - 0.03, y + h / 2)


def grid(s, x, y, w, rows, colw, size=11, h_row=0.36, left=True):
    t = table(s, x, y, w, rows, colw, size, h_row)
    if left:
        for r_ in t.rows:
            for c_ in r_.cells:
                c_.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT
                c_.text_frame.word_wrap = True
    return t


def eqimg(latex, name, fs=20):
    """Render a formula with matplotlib mathtext to the deck chart folder; returns (name, aspect)."""
    import matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
    matplotlib.rcParams["mathtext.fontset"] = "stix"
    fig = plt.figure(figsize=(0.01, 0.01)); fig.text(0, 0, f"${latex}$", fontsize=fs, color="#" + INK)
    fig.savefig(CH / f"eq_{name}.png", dpi=300, bbox_inches="tight", pad_inches=0.03, transparent=True); plt.close(fig)
    from PIL import Image
    im = Image.open(CH / f"eq_{name}.png"); return f"eq_{name}", im.width / im.height


def eq(s, latex, name, x, y, h=0.4, maxw=None, fs=20):
    n, ar = eqimg(latex, name, fs)
    if maxw and h * ar > maxw:
        h = maxw / ar
    pic(s, n, x, y, h=h)
    return h * ar


HSN = {}  # hypothesis -> slide number where it is tested (filled as slides are built)


def hyp(s, items):
    """Small tag in the bottom-right corner: which hypothesis this slide tests and the verdict."""
    n = len(prs.slides)
    groups = {}
    for k, verdict in items:
        HSN.setdefault(k, n); groups.setdefault(verdict, []).append(k)
    parts = []
    for verdict, ks in groups.items():
        lab = "Hypothesis " + ks[0] if len(ks) == 1 else "Hypotheses " + ", ".join(ks[:-1]) + " and " + ks[-1]
        parts.append(f"{lab}: {verdict}")
    line = "  ·  ".join(parts)
    w = min(6.2, 0.6 + 0.075 * len(line))
    r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(GX + GW - w), Inches(6.6), Inches(w), Inches(0.34))
    r.fill.solid(); r.fill.fore_color.rgb = rgb("FFFFFF"); r.line.color.rgb = rgb(ACC); r.line.width = Pt(1); r.shadow.inherit = False
    tf = r.text_frame; tf.margin_left = tf.margin_right = Inches(0.08); tf.margin_top = tf.margin_bottom = Inches(0.0); tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p_ = tf.paragraphs[0]; p_.alignment = PP_ALIGN.CENTER; r_ = p_.add_run(); r_.text = line
    r_.font.size = Pt(9.5); r_.font.name = BODY; r_.font.bold = True; r_.font.color.rgb = rgb(ACC)


# =========================================================== 1 TITLE
s = prs.slides.add_slide(BLANK); s.background.fill.solid(); s.background.fill.fore_color.rgb = rgb(BG)
tb(s, GX, 0.5, 6, 0.3, "ECON F355  /  Business Analysis & Valuation", 10, INK, MONO)
tb(s, 7.0, 0.5, 5.73, 0.3, "Group 27  /  Prices as of 30 October 2026", 10, INK, MONO, align=PP_ALIGN.RIGHT)
bar(s, GX, 0.86, GW, 0.012, INK)
bar(s, GX, 2.05, 0.42, 0.42, ACC)
tb(s, GX, 2.6, 12, 1.4, "Paying for", 60, INK, HEAD)
tb(s, GX, 3.6, 12, 1.4, "the Future", 60, INK, HEAD)
tb(s, GX, 4.9, 9, 0.8, "Are the share prices of DLF, Godrej Properties and Phoenix Mills justified by the cash these businesses will earn?", 19, INK, SERIF)
bar(s, GX, 6.25, GW, 0.008, INK)
tb(s, GX, 6.38, 7, 0.6, ["Saatvik Nagpal  ·  Atharavaa Khanzode", "Prof. Mohit Kumar  ·  BITS Pilani, K K Birla Goa Campus"], 11, INK, BODY)
for i, c in enumerate(CO):
    x = 9.3 + i * 1.15
    bar(s, x, 6.42, 0.18, 0.18, COL[c]); tb(s, x + 0.25, 6.38, 0.9, 0.3, NM[c], 10, INK, BODY)
notes(s, "Good evening. We valued three Indian real-estate companies. Each one stands for a different way of making money in this sector. "
         "DLF builds luxury homes and also owns a large office business. Godrej Properties builds housing in many cities. Phoenix Mills owns and runs shopping malls. "
         "Our question was simple: can today's share prices be justified by the cash these businesses will earn?")

# =========================================================== 2 THE QUESTION
s = slide("The question we set out to answer", label="Where we started",
          source=S(1, 8))
pe = {c: RV[NMV[c]][12] for c in CO}
BLK = [("Background", ["Real estate is one of India's biggest sectors", "We picked one company per business model: luxury homes and offices (DLF), housing in many cities (Godrej), malls (Phoenix)"]),
       ("The puzzle", [f"The shares trade at {pe['DLF']:.0f}, {pe['GPL']:.0f} and {pe['PML']:.0f} times earnings", "A developer books revenue only when a project is finished, so profits lag sales by 3–4 years", "So the usual ratios can mislead"]),
       ("Our question", ["Can the cash these businesses will earn justify today's prices?", "If not, what must an investor believe to pay them?"]),
       ("Our short answer", [f"Holding our other DCF assumptions fixed, the prices imply roughly {GLO:.0%}–{GHI:.0%} growth a year for ever; our base case is 5.5%", "Godrej is the closest to fair value; Phoenix is the most expensive"])]
for i, (lab, items) in enumerate(BLK):
    x = GX + i * 3.06; last = i == 3
    bar(s, x, 1.85, 2.86, 0.08 if last else 0.03, ACC if last else INK)
    tb(s, x, 2.0, 2.86, 0.3, lab, 13, ACC if last else INK, HEAD, True)
    tb(s, x, 2.45, 2.8, 4.0, [[("•  ", False, ACC), (t, last, ACC if last else INK)] for t in items], 13.5, INK, BODY)
notes(s, "These shares trade at high multiples of earnings. But the accounting makes profits look small, because a developer only books revenue when a building is finished. "
         "So we asked whether the cash these businesses will earn can justify the prices, and if not, what you have to believe to pay them. "
         "Our short answer is on the right. We will now show how we got there, step by step.")

# =========================================================== 3 DATA AND SOURCES
s = slide("Our data and sources, and what we used each one for", label="Data and sources")
rows = [["#", "What", "Where from", "Used for"]] + [[str(i + 1), a, b, c] for i, (a, b, c) in enumerate(SRC)]
grid(s, GX, 1.55, GW, rows, [0.4, 5.6, 2.8, 3.33], 10, 0.41)
tb(s, GX, 6.62, 12, 0.35, "Each later slide names its sources with these numbers. Data cut-off: 31 October 2026 (prices as of the 30 October close).", 8.5, MUTE, BODY)
notes(s, "This is everything we used. The numbers on the left appear in the source line at the bottom of each slide, so you can see where every figure comes from. "
         "We stopped collecting data on 31 October.")

# =========================================================== 4 VALUE MAP
s = slide("What drives the value of a property company: the map we worked from", label="The big picture", source=S(2, 3, 10))
cx, cy, cw, ch = 5.17, 3.5, 3.0, 1.0
box(s, cx, cy, cw, ch, ["Equity value", "what the shares are worth"], fill=INK, line=INK, color="FFFFFF", size=16, bold=True)
NODES = [("1  Land bank", "land owned for future projects", 0.6, 1.75), ("2  Pre-sales and advances", "buyers pay before the flat is built", 4.67, 1.75),
         ("3  Rental assets", "offices and malls that earn rent", 8.73, 1.75),
         ("4  Cost of capital", "the return investors demand", 0.6, 5.2), ("5  Regulation (RERA)", "rules on escrow, disclosure, delivery", 4.67, 5.2),
         ("6  Property and credit cycle", "interest rates, lending, demand", 8.73, 5.2)]
for lab, sub, x, y in NODES:
    box(s, x, y, 4.0, 0.95, [lab, sub], size=14, bold=True)
    nx, ny = x + 2.0, (y + 0.95 if y < cy else y)
    arrow(s, nx, ny, cx + cw / 2 + (nx - (cx + cw / 2)) * 0.35, cy if y < cy else cy + ch, ACC, 1.25)
tb(s, 0.6, 3.45, 4.2, 1.0, ["Inputs 1–3 add value.", "Inputs 4–6 decide how much", "of it investors will pay for."], 12, MUTE, SERIF)
tb(s, 8.6, 3.45, 4.1, 1.0, ["The accounts hide 1, 2 and 3:", "land at old cost, advances as", "a liability, malls at cost."], 12, MUTE, SERIF, align=PP_ALIGN.RIGHT)
notes(s, "Before building anything we drew this map. Six things decide what a property company is worth. The top three create value: land, money from buyers who pay early, and rental assets. "
         "The bottom three decide how much of that value investors will pay for: the return they demand, regulation, and the cycle. The next slide explains each one.")

# =========================================================== 5 INPUTS EXPLAINED
s = slide("Each input, how we measured it, and how it moves equity value", label="The big picture", source=S(2, 3, 4, 6, 7))
rows = [["Input", "What it is", "How we used it", "Effect on equity value"],
        ["1  Land bank", "Land held for future projects, shown in the books at what it cost years ago",
         f"DLF market value minus office stake, profit on 5 years of home sales and net cash = what the price pays for other land: about ₹{NAV['dlf_psf']:,.0f} per sq ft vs ₹{NAV['dlf_book_psf']:,.0f} in the books", "More, cheaper land means more future projects; the books understate it"],
        ["2  Pre-sales and advances", "Buyers pay in instalments before completion; the money sits as a liability",
         "Used bookings and advances to forecast revenue; advances reduce the capital a developer must put in", "Cheap funding from customers means less reinvestment and more free cash"],
        ["3  Rental assets", "Offices (DLF's DCCDL) and malls (Phoenix) that earn steady rent",
         "Forecast rent growth; compared the rental yield with listed REITs and the bond yield", "Steady rent growth raises value and lowers risk"],
        ["4  Cost of capital", "The return investors require for the risk taken",
         f"Built from the bond yield, beta and the equity risk premium: {pc(D['W WACC'])} DLF, {pc(G['W WACC'])} Godrej, {pc(P['W WACC'])} Phoenix", "A higher rate means future cash is worth less today"],
        ["5  Regulation (RERA)", "The 2016 law: 70% of buyer money goes to a project escrow account; projects must disclose status",
         "Treated escrow cash as not free; measured the cost of delays", "Rewards developers buyers trust; delays cut value"],
        ["6  Property and credit cycle", "Interest rates, bank and NBFC lending, housing demand",
         "Studied 20 years of prices and how shares reacted to shocks", "Downturns delay sales; credit freezes hurt weaker developers most"]]
grid(s, GX, 1.55, GW, rows, [2.1, 3.3, 3.9, 2.83], 10.5, 0.7)
hyp(s, [("7", "supported")])
notes(s, "Here is each input in more detail. For example, land is shown in DLF's books at about eighteen hundred rupees per square foot, but the share price implies much more. "
         "Customer advances matter because buyers fund construction, so the developer needs less of its own capital. And the cost of capital works the other way: the higher it is, the less future cash is worth today.")

# =========================================================== 6 APPROACH
s = slide("How we went about it: six steps", label="Our approach", source=S(10))
DESC = ["Strategy (Porter's five forces, BCG matrix, value chain) and 20 years of history",
        "Rebuild the accounts so operating profit is separate from interest income, joint ventures and one-off gains",
        "Key ratios, return on equity broken into its parts, economic profit",
        "Beta, risk-free rate, equity risk premium, cost of debt, WACC",
        "Discounted cash flow, comparison with peers, the brokers' asset-based method",
        "How the shares reacted to past events; what happened to developers that failed"]
bw, gap = 1.75, 0.326
for i, ((k, lab), d) in enumerate(zip(STEPS, DESC)):
    x = GX + i * (bw + gap)
    tb(s, x, 1.75, bw, 0.6, k, 30, ACC, MONO)
    box(s, x, 2.45, bw, 0.95, lab, size=12.5, bold=True, fill=INK if i == 4 else "FFFFFF", color="FFFFFF" if i == 4 else INK)
    if i < 5:
        arrow(s, x + bw + 0.03, 2.92, x + bw + gap - 0.03, 2.92)
    tb(s, x, 3.55, bw, 1.8, d, 11.5, INK)
bar(s, GX, 5.35, GW, 0.008, INK)
bullets(s, GX, 5.45, 12.1, ["Before starting, we wrote down 12 hypotheses so the data could prove us wrong (next slide)",
                             "A red tag at the bottom right of a slide shows when a hypothesis is tested and what we found"], 12.5)
notes(s, "We followed the order of the course in six steps. The bar at the top of the next slides shows which step we are on. Step five, the valuation, is the heart of the project.")

# =========================================================== 7 HYPOTHESES UP FRONT
HYP0 = [("1", "Share prices assume more growth than a normal long-run rate"), ("2", "Large developers are riskier than the average Indian real-estate firm"),
        ("3", "Beta changes through the property cycle"), ("4", "Rising interest rates hurt developers' shares"), ("5", "Real-estate shares follow house prices"),
        ("6", "Customer advances fund developers' growth"), ("7", "Book value understates the capital really in the business (land at old cost)"),
        ("8", "Phoenix is priced for growth, not for its rental yield"), ("9", "Brokers reach today's prices only by paying for land and growth"),
        ("10", "Deals and launches move share prices; profit surprises do not"), ("11", "Shocks are temporary; failing to deliver projects is permanent"),
        ("12", "Companies sell new shares after their prices have run up")]
s = slide("Before we started: the 12 hypotheses we set out to test", label="Our approach", source=S(10, 11))
HYP_SLIDE = s
notes(s, "Before touching the data we wrote down twelve things we expected to find, so the analysis could prove us wrong. "
         "The column on the right says where each one is tested. Watch for the red tag in the corner of those slides; the full results are at the end.")

# =========================================================== 8 STRATEGY (Porter + BCG matrix)
s = slide("Step 1: how each company makes money, and how strong its position is", 1, source=S(1, 2, 3, 6))
grid(s, GX, 1.7, 5.9, [["Porter's five forces", "Strength", "Why"], ["New entrants", "Low–medium", "Land, approvals and buyer trust are hard to get"],
                       ["Supplier power", "High", "Owners of good land can name their price"], ["Buyer power", "Medium", "Mid-market buyers shop on price; luxury buyers less so"],
                       ["Substitutes", "Medium", "Renting, REITs; online shopping for malls"], ["Rivalry", "High but easing", "Many small builders, now consolidating"]],
     [1.7, 1.25, 2.95], 10, 0.42)
bullets(s, GX, 4.45, 5.9, ["After RERA, buyers prefer trusted brands: big listed developers gain share",
                           "Value chain: developers earn from land and pre-sales; customers fund construction",
                           "Malls need heavy capital up front, so we assume ₹2 of new revenue per ₹1 of capital for developers, only ₹0.50 for Phoenix"], 11.5)
# BCG matrix: x = relative market share (high on the left, as in the classic chart), y = market growth
MX, MY, MW, MH = 7.55, 1.75, 5.0, 4.2
tb(s, 6.85, 1.38, 5.9, 0.3, "BCG matrix: each business by market growth and market share", 11.5, INK, HEAD, True)
for (qx, qy, lab) in [(0, 0, "Stars"), (1, 0, "Question marks"), (0, 1, "Cash cows"), (1, 1, "Dogs")]:
    r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(MX + qx * MW / 2), Inches(MY + qy * MH / 2), Inches(MW / 2), Inches(MH / 2))
    r.fill.solid(); r.fill.fore_color.rgb = rgb("FFFFFF" if (qx + qy) % 2 == 0 else "F4F5F6"); r.line.color.rgb = rgb(RULE); r.line.width = Pt(0.75); r.shadow.inherit = False
    tb(s, MX + qx * MW / 2 + 0.08, MY + qy * MH / 2 + 0.05, 2.3, 0.3, lab, 11, MUTE, HEAD, True)
arrow(s, MX, MY + MH + 0.05, MX, MY - 0.05, INK, 1.25)
arrow(s, MX + MW, MY + MH + 0.05, MX - 0.05, MY + MH + 0.05, INK, 1.25)
tb(s, 6.85, MY + MH / 2 - 0.45, 0.68, 0.9, ["Market", "growth", "(high ↑)"], 9, INK, BODY)
tb(s, MX, MY + MH + 0.1, MW, 0.3, "← High          Relative market share          Low →", 9, INK, BODY, align=PP_ALIGN.CENTER)
BCG = [("Godrej, core cities", 0.07, 0.17, ACC), ("DLF luxury homes", 0.11, 0.35, NAVY), ("Godrej, new cities", 0.57, 0.27, ACC),
       ("DLF offices (DCCDL)", 0.07, 0.65, NAVY), ("Phoenix malls", 0.13, 0.83, RUST)]
for lab, fx, fy, col in BCG:
    d = 0.32; cx_, cy_ = MX + fx * MW, MY + fy * MH
    o = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx_ - d / 2), Inches(cy_ - d / 2), Inches(d), Inches(d))
    o.fill.solid(); o.fill.fore_color.rgb = rgb(col); o.line.fill.background(); o.shadow.inherit = False
    tb(s, cx_ + d / 2 + 0.04, cy_ - 0.15, 2.1, 0.3, lab, 10, INK, BODY, True)
tb(s, MX, MY + MH + 0.38, MW, 0.3, "Placement is our judgement from ANAROCK market growth, bookings and market share", 8.5, MUTE, BODY, align=PP_ALIGN.CENTER)
notes(s, "Step one: strategy. Using Porter's five forces, the hard part of this business is getting land and approvals, and since RERA, buyer trust. "
         "In the BCG matrix, growth is on the vertical axis and market share on the horizontal. DLF's luxury homes and Godrej's core cities are stars; Godrej's new cities are question marks; DLF's offices and Phoenix's malls are cash cows: steady cash, slower growth. The value chain tells us where money is made, and it also tells us how much capital each business needs, which we use later in the DCF.")

# =========================================================== 8 CYCLE
s = slide("Step 1: a boom-and-bust sector; DLF is still below its 2008 peak", 1, source=S(1, 5, 8))
chart(s, "long_cycle", GX, 1.7, 8.0, "Top: value of ₹100 invested in 2010.  Bottom: how far each share is below its previous high",
      "crashes of 50–90% in 2008 and 2016–20; DLF is still below its 2008 high")
story(s, ["Collected monthly share prices back to 2007"],
      [f"DLF has returned only {pc(LC['DLF'][2])} a year since listing in 2007", "Phoenix fell 90% in 2008", "Every stock has had several falls of 50% or more"],
      ["Valuations must allow for the cycle", "The last five years were a boom and flatter the sector"])
notes(s, "This chart shows share prices since 2007. The top panel is the value of a hundred rupees invested in 2010; the bottom shows how far each share is below its previous high. "
         "DLF listed at the top of the 2007 boom and is still below that peak.")

# =========================================================== HOUSING vs SHARES
s = slide("Step 1: real-estate shares do not follow house prices", 1, source=S(5, 8))
chart(s, "housing", GX, 1.7, 12.13, "Left: house prices since 2009.  Right: change over the past year, real-estate shares (red) vs house prices (black)",
      "house prices rise slowly and steadily; real-estate shares swing between −50% and +140% with no link to them")
bullets(s, GX, 5.75, 12.1, [f"House prices grew {pc(HS['Real house-price CAGR'])} a year after inflation since 2009 (BIS index for India)",
                            f"Correlation of yearly changes: {HS['Correlation: realty YoY vs house-price YoY (same quarter)']:.2f} (60 quarters). No sign that shares follow house prices; they react to interest rates, credit and sales news"], 11.5)
hyp(s, [("5", "rejected")])
notes(s, "We expected real-estate shares to move with house prices. The black line on the right is the yearly change in house prices: steady, a few percent. The red line is the Nifty Realty index: it swings wildly. "
         "The correlation is minus 0.24, close to zero. So we rejected this hypothesis: shares respond to interest rates, credit and sales, not to the house-price index.")

# =========================================================== 9 RECAST
s = slide("Step 2: once we remove one-off and non-operating income, core profit looks very different", 2, source=S(1, 2, 10))
flow(s, GX, 1.75, 8.0, 0.7, ["Reported profit", "minus interest earned on cash", "minus one-off gains", "minus joint-venture share", "Core operating profit"], hi=4, size=10)
chart(s, "profit_mix", GX, 2.65, 8.0, "What each company's FY26 profit is made of (₹ crore)", "only Phoenix's profit comes mainly from its own operations", h=3.2)
story(s, ["Rebuilt each income statement and balance sheet", "Split profit into: operations, interest on cash, one-off gains, joint ventures"],
      ["Godrej's core business made a loss in FY26; its profit came from interest income and one-off gains", f"About {pc(D['JV/associate share of PAT'][3],0)} of DLF's profit is its share of the office joint venture (DCCDL)",
       "Phoenix's profit is mostly operating"],
      ["We value the core business and the joint venture separately, so nothing is counted twice"])
notes(s, "Step two: cleaning the accounts. We took reported profit and removed interest earned on cash, one-off gains and the share of joint ventures. What is left is the profit from the core business. "
         "For Godrej that was actually a loss in FY26.")

# =========================================================== 10 KEY RATIOS
s = slide("Step 3: key ratios — similar returns on equity, earned in very different ways", 3, source=S(1))
R = lambda c, k, i=3: N[c][k][i]
rows = [["FY26", "DLF", "Godrej", "Phoenix", "What it tells us"],
        ["Return on equity", *[pc(R(c, "Return on equity (avg)")) for c in CO], "All three earn 10–11% for shareholders"],
        ["Net profit margin", *[pc(R(c, "Net profit margin (owners)"), 0) for c in CO], "DLF keeps the most of each rupee of sales"],
        ["Asset turnover (sales ÷ assets)", *[f"{R(c, 'Asset turnover (x)'):.2f}x" for c in CO], "Phoenix uses its assets hardest"],
        ["Equity multiplier (assets ÷ equity)", *[f"{R(c, 'DP Equity multiplier', 2):.2f}x" for c in CO], "Godrej relies most on borrowed money"],
        ["Debt to equity", *[f"{R(c, 'Debt / equity (x)'):.2f}x" for c in CO], "DLF has almost no debt"],
        ["Interest cover (profit ÷ interest paid)", *[f"{R(c, 'Cash interest coverage: EBIT / interest paid (x)'):.1f}x" for c in CO], "Godrej's cover is thin"],
        ["Operating cash flow ÷ profit", *[f"{R(c, 'CFO / PAT (x)'):.2f}x" for c in CO], "Godrej's cash flow is negative: it is buying land"],
        ["Return on invested capital (ROIC)", *[pc(R(c, "ROIC = NOPAT / avg invested capital")) for c in CO], "Below the cost of capital for all three"],
        ["Economic profit (EVA, ₹ cr)", *[f"{N[c]['EVA = NOPAT − WACC × opening NOA'][2]:,.0f}" for c in CO], "Negative: none earns its cost of capital today"]]
t = grid(s, GX, 1.7, GW, rows, [3.6, 1.35, 1.35, 1.35, 4.48], 10.5, 0.42)
for r_ in list(t.rows)[1:]:
    for j in (1, 2, 3):
        r_.cells[j].text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
bullets(s, GX, 6.0, 12.1, ["DuPont breakdown: return on equity = margin × asset turnover × equity multiplier. DLF earns through margin, Godrej through leverage, Phoenix through turnover"], 11.5)
notes(s, "Step three: performance. All three earn about ten to eleven percent on equity. But the DuPont breakdown shows they get there differently: DLF through high margins, Godrej through borrowing, Phoenix through using its assets hard. "
         "Return on invested capital is below the cost of capital for all three, so economic profit is negative. The share prices must be paying for future growth, not today's returns.")

# =========================================================== 11 BETA
s = slide("Step 4: how we got beta, and why Phoenix is treated differently", 4, source=S(1, 4, 8, 10))
BM = N["Beta_Monthly"]
# top: the common starting point
box(s, GX, 1.6, GW, 0.62, "", fill="FFFFFF")
tb(s, GX + 0.12, 1.66, 5.6, 0.5, ["Start: regress each stock's monthly return on the Nifty 50 (5 years).", "Beta = the slope: how much the share moves when the market moves 1%."], 11, INK, BODY)
eq(s, r"R_{stock} = \alpha + \beta \, R_{Nifty} + \varepsilon", "beta_reg", 7.6, 1.7, h=0.42, maxw=4.9)
LANES = [
    (2.45, 1.2, ["DLF and Godrej", "developers: bottom-up beta"], NAVY,
     [("1  Remove each of 12 peers' debt", r"\beta_U = \frac{\beta_L}{1 + (1-t)\,D/E}"),
      ("2  Take the median", rf"\tilde{{\beta}}_U = {N['BU_median']:.2f}"),
      ("3  Add back own debt", r"\beta_L = \beta_U\,[1 + (1-t)\,D/E]")],
     f"DLF {D['W Beta used']:.2f}  ·  Godrej {G['W Beta used']:.2f}"),
    (3.85, 1.2, ["Phoenix", "a landlord: own beta, adjusted"], RUST,
     [(f"1  Own regression beta", rf"\beta_{{raw}} = {BM['Phoenix Mills']['Raw beta (SLOPE)']:.2f}"),
      ("2  Blume: pull towards 1", r"\beta = 0.67\,\beta_{raw} + 0.33"), None],
     f"Phoenix {P['W Beta used']:.2f}"),
    (5.25, 1.05, ["Second version", "check only, not our base"], MUTE,
     [("1  Damodaran: 156 Indian real-estate firms", None), (f"2  Unlevered beta {IB['Unlevered beta, cash-corrected'][0]:.2f}: low because small stocks trade rarely", None), None],
     "WACC 4–5 points lower"),
]
bar(s, 0.42, 2.22, 0.02, 5.25 + 1.05 / 2 - 2.22, INK)
for y, h, lab, col, steps, res in LANES:
    arrow(s, 0.42, y + h / 2, GX - 0.02, y + h / 2, INK, 1.0)
    bar(s, GX, y, 0.06, h, col)
    tb(s, GX + 0.12, y + 0.1, 1.9, h - 0.1, [[(lab[0], True, INK)], [(lab[1], False, MUTE)]], 11, INK, BODY)
    xs = [2.75, 5.55, 8.35]
    for i, st in enumerate(steps):
        if st is None:
            continue
        txt, ltx = st
        box(s, xs[i], y, 2.55, h, "", fill="FFFFFF")
        tb(s, xs[i] + 0.06, y + 0.04, 2.45, 0.5, txt, 10, INK, BODY, True)
        if ltx:
            eq(s, ltx, f"b_{int(y*100)}_{i}", xs[i] + 0.1, y + 0.5, h=min(0.55, h - 0.58), maxw=2.35)
        nxt = next((j for j in range(i + 1, 3) if steps[j] is not None), None)
        arrow(s, xs[i] + 2.57, y + h / 2, (xs[nxt] if nxt is not None else 11.1) - 0.02, y + h / 2, INK, 1.0)
    box(s, 11.1, y + 0.15, 1.63, h - 0.3, res, fill=col if col != MUTE else "FFFFFF", line=col, color="FFFFFF" if col != MUTE else INK, size=11, bold=True)
hyp(s, [("2", "supported"), ("3", "supported")])
notes(s, "Step four: the discount rate, starting with beta. Beta is the slope of a regression of the share's monthly returns on the market. A single regression is noisy, so we used the bottom-up method. We took twelve listed developers, removed the effect of each one's debt to get an unlevered beta, took the median, about 1.31, "
         "and then relevered it with each company's own debt to equity. DLF has almost no debt, so its beta stays at 1.32; Godrej has more debt, so its beta rises to 1.64. "
         "Phoenix owns malls and earns rent on long leases, which is steadier than building and selling homes, so developer betas would overstate its risk. Its own regression is reliable, so we used it, adjusted towards one with the Blume formula. "
         "Damodaran's industry beta is shown only as a second version, because it is pulled down by small stocks that rarely trade.")

# =========================================================== 12 WACC
s = slide("Step 4: from beta to the cost of capital (WACC)", 4, source=S(4, 5, 10))
flow(s, GX, 1.62, 12.13, 0.5, ["Risk-free rate", "plus beta × equity risk premium", "= cost of equity", "with cost of debt after tax", "weighted by market values", "= WACC"], hi=5, size=10.5)
eq(s, r"K_e = R_f + \beta \times ERP", "ke", GX, 2.22, h=0.4)
eq(s, r"WACC = K_e\,\frac{E}{D+E} + K_d\,(1-t)\,\frac{D}{D+E}", "wacc", 4.4, 2.18, h=0.48)
tb(s, 9.4, 2.24, 3.33, 0.4, "We use WACC, not Ke, because our cash flow belongs to lenders and shareholders", 9.5, ACC, BODY)
rows = [["", "DLF", "Godrej", "Phoenix", "How we got it"],
        ["Risk-free rate", pc(I['Rupee risk-free rate = G-Sec − default spread'], 2), "same", "same", f"10-year G-Sec {pc(I['India 10-yr G-Sec yield'],2)} minus India's default spread {pc(I['India sovereign default spread (Baa3)'],2)}"],
        ["Equity risk premium", pc(I['India total ERP = mature ERP + CRP'], 2), "same", "same", f"Mature market {pc(I['Mature market ERP'],2)} + India country risk {pc(I['India country risk premium (CRP)'],2)} (Damodaran)"],
        ["Beta", f"{D['W Beta used']:.2f}", f"{G['W Beta used']:.2f}", f"{P['W Beta used']:.2f}", "Previous slide"],
        ["Cost of equity", pc(D['W Cost of equity (CAPM)']), pc(G['W Cost of equity (CAPM)']), pc(P['W Cost of equity (CAPM)']), "Risk-free rate + beta × premium (CAPM)"],
        ["Credit rating (from interest cover)", D['W Synthetic rating'], G['W Synthetic rating'], P['W Synthetic rating'], "Interest cover mapped to a rating and its spread"],
        ["Cost of debt after tax", pc(D['W After-tax Kd']), pc(G['W After-tax Kd']), pc(P['W After-tax Kd']), f"(Risk-free + spreads) × (1 − {pc(I['Marginal corporate tax rate'],1)} tax)"],
        ["Debt weight (market values)", pc(D['W D / V']), pc(G['W D / V']), pc(P['W D / V']), "Debt ÷ (debt + market value of equity)"],
        ["WACC", pc(D['W WACC']), pc(G['W WACC']), pc(P['W WACC']), "Cost of equity × E/V + cost of debt × D/V"]]
rows.append(["WACC with the industry beta (second version)", pc(D['W_B']['wacc']), pc(G['W_B']['wacc']), pc(P['W_B']['wacc']), "Shown alongside; not our base case"])
t = grid(s, GX, 2.78, GW, rows, [3.1, 1.25, 1.25, 1.25, 5.28], 10, 0.34)
for r_ in list(t.rows)[1:]:
    for j in (1, 2, 3):
        r_.cells[j].text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
hyp(s, [("4", "weak support")])
notes(s, "This is how we built the cost of capital. The risk-free rate is the ten-year government bond yield minus India's default spread, because the government bond itself carries some default risk. "
         "Cost of equity is the risk-free rate plus beta times the equity risk premium. For debt we gave each company a rating based on its interest cover. Weighting by market values gives WACCs of about 15 percent for the developers and 12.5 percent for Phoenix.")

# =========================================================== 13 GROWTH
s = slide("Step 5: how we estimated the growth rate", 5, source=S(1, 2, 3, 10))
rows = [["", "DLF", "Godrej", "Phoenix"],
        ["Reinvestment rate FY26 (new capital ÷ operating profit after tax)", pc(N['DLF']['Reinvestment rate = ΔNOA / NOPAT'][2], 0), "n.m. (loss)", pc(N['PML']['Reinvestment rate = ΔNOA / NOPAT'][2], 0)],
        ["Return on invested capital (ROIC)", pc(R('DLF', 'ROIC = NOPAT / avg invested capital')), pc(R('GPL', 'ROIC = NOPAT / avg invested capital')), pc(R('PML', 'ROIC = NOPAT / avg invested capital'))],
        ["Textbook growth = reinvestment rate × ROIC", "negative", "negative", pc(N['PML']['Reinvestment rate = ΔNOA / NOPAT'][2] * R('PML', 'ROIC = NOPAT / avg invested capital'))],
        ["Revenue growth we used, FY27 → FY31", " · ".join(pc(g, 0) for g in D['DCF growth']), " · ".join(pc(g, 0) for g in G['DCF growth']), " · ".join(pc(g, 0) for g in P['DCF growth'])],
        ["Why", "Advances 2.9x revenue; FY27 cut as H1 revenue fell 37%", "Advances 7.8x revenue: booked revenue catches up", "New malls and rent rises; guidance 14–15%"]]
t = grid(s, GX, 1.7, 8.2, rows, [3.2, 1.65, 1.65, 1.7], 9, 0.42)
eq(s, r"g = \mathrm{Reinvestment\ rate} \times ROIC", "g_fund", GX, 5.92, h=0.36, maxw=4.0)
eq(s, r"\mathrm{Reinvestment}_t = \frac{\Delta \mathrm{Revenue}_t}{\mathrm{Sales\ to\ capital}}", "reinv", 4.85, 5.8, h=0.56, maxw=3.9)
hyp(s, [("6", "supported for DLF")])
story(s, ["Tried the textbook formula first: growth = reinvestment rate × return on capital", "Then forecast revenue from sales already made but not yet booked"],
      ["The formula fails for developers: DLF's reinvestment is negative because customer advances fund it, and Godrej's ROIC is near zero",
       "It works for Phoenix: about 6%, close to our long-run rate"],
      ["Growth is paid for: reinvestment = new revenue ÷ sales-to-capital ratio", "After 5 years, growth fades to 5.5% by year 10"], x=9.05, w=3.68)
notes(s, "This is the question we expected most. The textbook says growth equals the reinvestment rate times return on capital. For Phoenix that gives about six percent, which is sensible. "
         "But it breaks down for developers. DLF's reinvestment is negative, because buyers' advances fund construction, and Godrej's return on capital is close to zero. "
         "So for the developers we forecast revenue from sales they have already made but not yet booked. DLF has advances of nearly three times revenue, Godrej nearly eight times. That revenue arrives as projects finish. "
         "Growth is never free in our model: every rupee of new revenue needs reinvestment, set by the sales-to-capital ratio.")

# =========================================================== 14 ROIC + STABLE PHASE
s = slide("Step 5: reinvestment, return on capital and the stable phase", 5, source=S(4, 10))
rows = [["", "DLF", "Godrej", "Phoenix", "Rule we followed"],
        ["Sales-to-capital (₹ new revenue per ₹1 capital)", f"{D['DCF s2c']:.1f}", f"{G['DCF s2c']:.1f}", f"{P['DCF s2c']:.1f}", "Developers need little capital; malls need a lot"],
        ["Target operating margin", pc(D['DCF margin'], 0), pc(G['DCF margin'], 0), pc(P['DCF margin'], 0), "Reached gradually by year 5"],
        ["ROIC: year 1 → year 10", *[f"{pc(abs(N[c]['DCF roic'][0]) if abs(N[c]['DCF roic'][0]) < 0.005 else N[c]['DCF roic'][0],0)} → {pc(N[c]['DCF roic'][-1],0)}" for c in CO], "Checked that returns stay plausible"],
        ["Stable growth rate (after year 10)", "5.5%", "5.5%", "5.5%", f"Not above the risk-free rate ({pc(I['Rupee risk-free rate = G-Sec − default spread'],1)})"],
        ["Stable return on new capital", "15%", "15%", "15%", "Slightly above the stable cost of capital"],
        ["Stable reinvestment rate = g ÷ return", "36.7%", "36.7%", "36.7%", "Growth must be paid for even in the long run"],
        ["Stable cost of capital (beta moves to 1)", pc(D['DCF stableWACC']), pc(G['DCF stableWACC']), pc(P['DCF stableWACC']), "Mature firms have average risk"],
        ["Terminal value as share of operating value", pc(N['DLF']['DCF']['Terminal value as % of operating value'], 0), pc(N['GPL']['DCF']['Terminal value as % of operating value'], 0), pc(N['PML']['DCF']['Terminal value as % of operating value'], 0), "Most value sits after year 10"]]
t = grid(s, GX, 1.7, GW, rows, [3.7, 1.55, 1.55, 1.55, 3.78], 10.5, 0.42)
for r_ in list(t.rows)[1:]:
    for j in (1, 2, 3):
        r_.cells[j].text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
eq(s, r"FCFF = NOPAT - \mathrm{Reinvestment}", "fcff", GX, 5.72, h=0.36, maxw=3.6)
eq(s, r"TV_{10} = \frac{FCFF_{11}}{WACC_{stable} - g}", "tv", 4.55, 5.58, h=0.62, maxw=3.3)
eq(s, r"\mathrm{Reinvestment\ rate}_{stable} = \frac{g}{RONIC} = \frac{5.5\%}{15\%}", "rr_st", 8.2, 5.58, h=0.62, maxw=4.5)
notes(s, "Here are the assumptions behind the long run. Growth in the stable phase is 5.5 percent, below the risk-free rate, because no company can grow faster than the economy for ever. "
         "We assume a 15 percent return on new capital, so the company must reinvest 5.5 divided by 15, about 37 percent of its profit, just to keep growing. Beta moves to one, because a mature company has average risk. "
         "Even so, most of the value sits in the terminal value, which is why the long-run growth rate matters so much.")

# =========================================================== 15 DCF RESULT
s = slide("Step 5: our DCF values are well below the share prices", 5, source=S(1, 4, 8))
rows = [["₹ crore unless stated", "DLF", "Godrej", "Phoenix"]]
keys = [("Present value of free cash flow, years 1–10", "PV of FCFF FY27–FY36"), ("Present value of terminal value", "PV of terminal value"),
        ("= Value of operating business", "Value of operating assets"), ("+ Cash and liquid investments", "Add: cash & liquid investments (FY26)"),
        ("+ Joint ventures (DLF: DCCDL offices)", "Add: JV / associate investments"), ("− Debt", "Less: total debt incl. leases"),
        ("− Minority shareholders", "Less: minority interest (proportional)"), ("= Equity value", "Equity value to owners")]
for lab, k in keys:
    rows.append([lab, *[f"{N[c]['DCF'][k]:,.0f}" for c in CO]])
rows.append(["Value per share (₹)", *[f"{vA[c]:,.0f}" for c in CO]]); rows.append(["Share price, 30 Oct 2026 (₹)", *[f"{price[c]:,.0f}" for c in CO]])
t = grid(s, GX, 1.7, 7.0, rows, [3.7, 1.1, 1.1, 1.1], 10, 0.36)
for r_ in list(t.rows)[1:]:
    for j in (1, 2, 3):
        r_.cells[j].text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
eq(s, r"\mathrm{Equity} = \sum_{t=1}^{10}\frac{FCFF_t}{(1+WACC)^{t}} + \frac{TV_{10}}{(1+WACC)^{10}} + \mathrm{Cash} + \mathrm{JV} - \mathrm{Debt} - \mathrm{Minority}", "equity", GX, 5.85, h=0.55, maxw=7.0)
chart(s, "implied_growth", 7.9, 1.7, 4.83, "Reverse DCF: growth for ever the price implies", f"holding our other DCF inputs fixed, {GLO:.0%}–{GHI:.0%} a year; our base case is 5.5%")
bullets(s, 7.9, 4.95, 4.83, [f"In 10,000 simulations, value beats price {pc(MC['GPL']['A']['prob_above_price'],0)} of the time for Godrej, almost never for the others",
                              [("So what: ", True, ACC), ("today's prices pay for growth that our cash-flow forecast does not show. The next slide shows the same pattern against other sectors.", False, ACC)]], 11)
notes(s, "This is the DCF bridge. We add the present value of ten years of free cash flow and the terminal value to get the operating business, then add cash and joint ventures and subtract debt and minority shareholders. "
         "All three values are far below the share prices. So we ran the model backwards, holding every other assumption fixed and solving only for long-run growth: the prices imply roughly nine to twelve percent a year for ever, against our base case of 5.5.")
hyp(s, [("1", "supported")])

# =========================================================== SECTOR COMPARISON
SEC = pd.read_csv(ROOT / "data/processed/v2/sector_compare.csv", index_col=0)
RED = SEC.loc["Real Estate (Development)"]
s = slide("Step 5: compared with other sectors, real estate is priced high for returns below its cost of capital", 5, source=S(4, 1))
chart(s, "sector_compare", GX, 1.7, 8.3, "55 Indian sectors: price ÷ earnings vs return on capital minus cost of capital",
      "the real-estate sectors and our three firms sit left of zero yet mostly above the market P/E")
story(s, ["Took Damodaran's January 2026 data for 55 Indian sectors (15+ firms each)", "Plotted each sector's P/E against its return on capital minus its cost of capital"],
      [f"Real-estate developers: P/E {RED['pe']:.0f}, about {RED['pe'] / 26.7:.1f} times the whole market's 27", f"Yet they earn {RED['roc']:.1%} on capital against a {RED['wacc']:.1%} cost of capital",
       "Sectors that earn well above their cost of capital (software services, household products, hospitals) trade at only 25–51x", "DLF (39x) and Phoenix (57x) also trade above the market P/E while earning below their cost of capital"],
      ["Investors pay a growth premium for real estate that today's returns do not support: the same conclusion as our DCF"], x=9.35, w=3.38)
notes(s, "To put our DCF result in context, we compared real estate with the rest of the Indian market. Each grey dot is a sector; up means investors pay more for each rupee of profit, right means the sector earns more than its cost of capital. "
         "Normally the two go together: sectors that earn well above their cost of capital get high multiples. Real-estate developers are the exception: about seventy-five times earnings, nearly three times the market, while earning less than their cost of capital. "
         "DLF and Phoenix show the same pattern. So the market is paying for future growth, which is exactly what the reverse DCF told us.")

# =========================================================== 16 CROSS-CHECKS
s = slide("Step 5: cross-checks — Godrej looks strongest on every method", 5, source=S(1, 2, 3, 9))
chart(s, "conclusion_methods", GX, 1.7, 8.0, "Each method's value as a percentage of the share price (100 = price)", "Godrej is highest on every method; DLF and Phoenix are below price on all but broker targets")
story(s, ["Compared each company with 10 listed developers on price-to-earnings", "Rebuilt the brokers' net asset value method: value each asset separately and add them up",
          "Collected broker target prices"],
      [f"Peers: Godrej is just below the peer median P/E ({med[0]:.0f}x); Phoenix is the most expensive", f"Net asset value: DLF's identifiable assets are worth {rs(NAV['dlf_nav_ps'])} a share; the rest of the price is paying for land",
       "Brokers use lower discount rates and pay for land and growth"],
      ["Godrej has the strongest relative valuation across the methods", "DLF and Phoenix both come in below market in our DCFs"])
hyp(s, [("8", "supported"), ("9", "supported")])
notes(s, "We checked the DCF in two other ways. Comparing with peers, Godrej trades just below the median multiple and Phoenix at the top. The brokers' net asset value method values each asset separately. "
         "It gets closer to the price, but only by using lower discount rates and giving value to land with no project planned yet. Godrej comes out strongest on every method; DLF and Phoenix reach their prices only on broker targets.")

# =========================================================== 17 THROUGH TIME
s = slide("Step 6: shocks pass quickly; deal news moves prices, profit surprises barely do", 6, source=S(1, 7, 8, 11))
chart(s, "event_macro", GX, 1.7, 8.0, "Extra share-price move over 3 days around 17 big events, beyond the market (%)", "falls of 9–16% after shocks like demonetisation, IL&FS and COVID")
story(s, ["Measured each stock's move beyond what the market explains, around 17 shocks and 12 company announcements", "Compared today's developers with six that failed"],
      ["Shock falls were reversed within a year", f"Asset sales to investors such as GIC added {pc(E['by_kind']['monetisation']['ann'])} on average", "Profit surprises explained almost nothing",
       f"Failed developers lost {pc(-E['survivorship']['total']['failed'],0)} since 2008"],
      [f"Delivery, not the cycle, is the lasting risk: a one-year delay costs DLF about ₹{DLY['mgmt_ps']:.0f} a share"])
hyp(s, [("10", "supported"), ("11", "supported"), ("12", "few cases")])
notes(s, "Our last step tested the story against history. We measured how each share moved on big event days, beyond what the overall market explained. Shocks hit hard but reversed within a year. "
         "Deal news moved prices; profit surprises did not, because reported profit reflects sales made years earlier. And developers that failed to deliver lost over ninety percent.")

# =========================================================== 18 CONCLUSION
s = slide("What we concluded", label="Conclusion", source=S(1, 2, 3, 4, 8, 9))
rows = [["₹ per share", "DLF", "Godrej", "Phoenix"],
        ["Share price (30 Oct 2026)", *[rs(price[c]) for c in CO]],
        ["DCF, average of both beta versions (weight 50%)", *[rs(FV[c]['dcf']) for c in CO]],
        ["Value at peer median P/E (25%)", *[rs(FV[c]['pe']) for c in CO]],
        ["Brokers' asset-based method (25%)", *[rs(FV[c]['prac']) for c in CO]],
        ["Weighted fair value", *[rs(FV[c]['fv']) for c in CO]],
        ["Upside / (downside)", *[pc(FV[c]['up'], 0) for c in CO]],
        ["Our view", "Reduce", "Hold", "Sell"]]
t = grid(s, GX, 1.7, 7.4, rows, [3.8, 1.2, 1.2, 1.2], 11, 0.44)
for r_ in list(t.rows)[1:]:
    for j in (1, 2, 3):
        r_.cells[j].text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
story(s, ["Weighted the methods: half on DCF, a quarter each on peers and the brokers' method"],
      ["Godrej: fair value close to the price; the cheapest of the three", "DLF: strong balance sheet, but priced for decades of growth", "Phoenix: excellent malls at a 3% yield; most expensive"],
      ["To pay today's prices you must believe these firms grow with India for ever, or accept a discount rate close to the bond yield"], x=8.45, w=4.28)
notes(s, "Bringing it together: we weighted the DCF at half, and peers and the brokers' method at a quarter each. Godrej's fair value is close to its price, so we would hold it. DLF is about half its price; Phoenix is well below. "
         "Owning these shares at today's prices means believing they grow with India for ever.")

# =========================================================== 19–20 HYPOTHESES
HYP = [("1", "Share prices assume more growth than a normal long-run rate", "Supported", f"Prices need {GLO:.0%}–{GHI:.0%} growth for ever; textbook limit is the risk-free rate (5.5%)"),
       ("2", "Large developers are riskier than the average Indian real-estate firm", "Supported", f"Betas {N['BU'][0][1]:.2f} (DLF) and {N['BU'][1][1]:.2f} (Godrej) vs industry average {IB['Levered beta (industry avg)'][0]:.2f}"),
       ("3", "Beta changes through the cycle", "Supported", f"36-month beta ranged DLF {RB['DLF'][0]:.1f}–{RB['DLF'][1]:.1f}, Godrej {RB['Godrej'][0]:.1f}–{RB['Godrej'][1]:.1f}, Phoenix {RB['Phoenix'][0]:.1f}–{RB['Phoenix'][1]:.1f}"),
       ("4", "Rising interest rates hurt developers", "Weak", f"About {pc(-RF['DLF'][2],0)} fall per 1-point rise in bond yields, but not statistically reliable"),
       ("5", "Real-estate shares follow house prices", "Rejected", f"Correlation of yearly changes is {HS['Correlation: realty YoY vs house-price YoY (same quarter)']:.2f}; shares swing far more"),
       ("6", "Customer advances fund growth", "Supported (DLF)", "DLF's invested capital fell while revenue grew; advances 2.9x revenue (DLF), 7.8x (Godrej)"),
       ("7", "Book value understates the real capital", "Supported", f"DLF land at ₹{NAV['dlf_book_psf']:,.0f}/sq ft in the books vs ~₹{NAV['dlf_psf']:,.0f} implied by the price"),
       ("8", "Phoenix is priced for growth, not for its rental yield", "Supported", f"Its yield is {pc(CAP['yield'])} vs {pc(CAP['reit_median'])} for listed REITs and 7.4% for bonds"),
       ("9", "Brokers reach the price only by paying for land and growth", "Supported", f"DLF's identifiable assets ₹{NAV['dlf_nav_ps']:,.0f}/share vs price ₹{price['DLF']:,.0f}; Phoenix {pc(NAV['pml_prem'],0)} above asset value"),
       ("10", "Deals and launches move prices; profit surprises do not", "Supported", f"Asset sales +{pc(E['by_kind']['monetisation']['ann'])} in 3 days; profit surprises explain under 15% of moves"),
       ("11", "Shocks are temporary; failure to deliver is permanent", "Supported", f"Shock falls reversed within a year; failed developers lost {pc(-E['survivorship']['total']['failed'],0)}"),
       ("12", "Companies sell new shares after price run-ups", "Supported (few cases)", f"Prices rose {pc(E['by_kind']['equity issue']['run'])} before issues and drifted {pc(E['by_kind']['equity issue']['drift'])} after (5 issues)")]
HOW = {"1": "Ran the DCF backwards", "2": "Regression betas vs Damodaran's industry data", "3": "Rolling 36-month regressions, 2010–2026", "4": "Regression of returns on market and bond-yield changes",
       "5": "Compared yearly changes in share prices and house prices", "6": "Tracked invested capital and advances FY23–26", "7": "Book land cost vs value implied by price",
       "8": "Compared yields with REITs and bonds", "9": "Rebuilt the brokers' asset-value method", "10": "Event study of company announcements and results days",
       "11": "Event study of 17 shocks; survivors vs failed firms", "12": "Returns before and after equity issues"}
for part, chunk in [(1, HYP[:6]), (2, HYP[6:])]:
    s = slide(f"Our 12 hypotheses: what we expected and what the data said ({part} of 2)", label="Hypotheses", source=S(1, 4, 5, 8, 11))
    rows = [["#", "What we expected", "How we tested it", "Result", "Why"]] + [[h, t_, HOW[h], r_, w_] for h, t_, r_, w_ in chunk]
    t = grid(s, GX, 1.65, GW, rows, [0.45, 3.3, 2.75, 1.45, 4.18], 10, 0.6)
    for i, (h, t_, r_, w_) in enumerate(chunk):
        cell = t.cell(i + 1, 3); run = cell.text_frame.paragraphs[0].runs[0]; run.font.bold = True
        run.font.color.rgb = rgb(ACC if r_.startswith("Rejected") else (MUTE if r_.startswith("Weak") else INK))
    notes(s, "Here are our hypotheses and what the data said. " + ("Ten were supported, one had weak support, and one was rejected: we expected real-estate shares to follow house prices, and they do not." if part == 1 else "These last six cover how the market prices land, rent and news."))

# =========================================================== 21 LIMITS
s = slide("What could change our answer, and what we would watch", label="Limits", source=S(2, 3, 6, 7))
bullets(s, GX, 1.75, 6.4, ["Data: four years of financial statements (FY23–FY26)",
                            "Discount rate: two reasonable betas give WACCs four to five points apart",
                            "Long run: most of the value sits after year 10, so the 5.5% growth limit matters most",
                            "Accounting: land and malls are held at old cost, so book-value ratios mislead",
                            "Cycle: the RBI raised rates to 5.50% in October 2026 and unsold homes are rising"], 13)
bar(s, 7.4, 1.75, 5.33, 0.03, INK)
tb(s, 7.4, 1.85, 5.3, 0.35, "What we would watch", 13, ACC, HEAD, True)
bullets(s, 7.4, 2.3, 5.33, ["Godrej: is booked sales turning into cash?", "DLF: do second-half launches sell as guided?", "Phoenix: rent growth in the new malls",
                             "DLF: any sale of its office stake", "Sector: interest rates and unsold stock"], 13)
bar(s, 7.4, 5.35, 0.3, 0.3, ACC); tb(s, 7.85, 5.28, 5.0, 0.6, "Thank you. We are happy to take questions.", 20, INK, HEAD)
notes(s, "These are the main things that could change our answer, and what we would watch. Thank you, we are happy to take questions.")

# =========================================================== APPENDIX
s = slide("Appendix: extra slides kept ready for questions", label="Appendix")
bullets(s, GX, 1.8, 12.1, ["These slides are not part of the talk. We show them only if a question needs more detail.",
                            "1  Sensitivity of value to the long-run assumptions", "2  10,000 simulations of the DCF", "3  The brokers' asset-based method, step by step",
                            "4  Survivors vs failed developers; REIT yields vs the bond yield", "5  The housing industry in numbers", "6  Beta of each of the 12 developers"], 14)
notes(s, "Appendix: only used if a question needs it.")

s = slide("Appendix 1: how value changes with the long-run assumptions (₹ per share)", label="Appendix", source=S(1, 4))
rows = [["Company and stable cost of capital", "Growth 5.5%", "6.5%", "7.5%", "8.5%", "Share price"]]
for c in CO:
    gr = imp[c]["terminal_grid"]
    for w_ in sorted(gr, key=float):
        rows.append([f"{NM[c]}, {float(w_):.1%}", *[("—" if gr[w_][g] is None else f"{gr[w_][g]:,.0f}") for g in ("0.055", "0.065", "0.075", "0.085")], f"{price[c]:,.0f}"])
grid(s, GX, 1.62, GW, rows, [3.6, 1.7, 1.7, 1.7, 1.7, 1.73], 8.5, 0.26, left=False)
_g10 = {c: imp[c]["terminal_grid"]["0.1000"]["0.085"] for c in CO}
tb(s, GX, 6.12, 12.1, 0.5, [f"What it shows: even at 8.5% growth for ever and a 10% stable cost of capital, DLF (₹{_g10['DLF']:,.0f} vs ₹{price['DLF']:,.0f}) and Phoenix (₹{_g10['PML']:,.0f} vs ₹{price['PML']:,.0f}) stay below their prices.",
                            "'—' = the cost of capital is no more than one percentage point above growth, where the terminal-value formula stops being meaningful."], 10, ACC, BODY)
notes(s, "Sensitivity table.")

s = slide("Appendix 2: 10,000 simulations of the DCF", label="Appendix", source=S(1, 4))
chart(s, "monte_carlo", GX, 1.7, 12.1, "Spread of DCF values when growth, margin, capital needs and discount rates vary at random", "the share price sits far to the right for DLF and Phoenix; Godrej has a real chance of being worth its price")
notes(s, "Monte Carlo.")

s = slide("Appendix 3: the brokers' asset-based (net asset value) method", label="Appendix", source=S(2, 3, 9))
chart(s, "nav_bridge", GX, 1.7, 12.1, "DLF: value of each part vs market value (left); Phoenix: asset value vs price (right)", "over half of DLF's market value is land with no project planned yet")
notes(s, "NAV bridge.")

s = slide("Appendix 4: survivors vs failed developers; REIT yields vs the bond yield", label="Appendix", source=S(5, 8))
chart(s, "survivors_reit", GX, 1.7, 12.1, "Left: today's developers vs six that failed (Jan 2008 = 100). Right: REIT yields vs 10-year bond yield (%)", "failure to deliver destroyed almost all value; REITs yield less than bonds because rents grow")
notes(s, "Survivors and REITs.")

s = slide("Appendix 5: the housing industry in numbers", label="Appendix", source=S(6))
chart(s, "industry_cycle", GX, 1.7, 12.1, "Top-7-city housing sales, launches and unsold stock (left); latest year growth vs the market (right)", "volumes barely grew since 2014; Godrej grew bookings faster than the market")
notes(s, "Industry data.")

s = slide("Appendix 6: beta of each of the 12 developers", label="Appendix", source=S(1, 4, 8))
rows = [["Developer", "Regression beta (vs Nifty 50)", "Debt ÷ equity", "Unlevered beta"]]
for b in N["BU"]:
    rows.append([b[0], f"{b[1]:.2f}", f"{b[4]:.2f}", f"{b[6]:.2f}"])
rows.append(["Median of the 12", "", "", f"{N['BU_median']:.2f}"])
grid(s, GX, 1.65, 8.0, rows, [3.2, 2.0, 1.4, 1.4], 10, 0.34)
notes(s, "The twelve developers behind the bottom-up beta.")

# ---------- fill the up-front hypotheses slide now that we know where each is tested
rows = [["#", "What we expected", "Tested on slide"]] + [[k, txt, str(HSN.get(k, "—"))] for k, txt in HYP0]
t = grid(HYP_SLIDE, GX, 1.6, GW, rows, [0.6, 9.4, 2.13], 11, 0.36)
for r_ in list(t.rows)[1:]:
    r_.cells[2].text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER

prs.save(OUT); print("saved", OUT, "slides", len(prs.slides), "tests", HSN)
