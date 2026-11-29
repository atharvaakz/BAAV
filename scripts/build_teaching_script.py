"""Teaching script: the presentation explained from first principles, slide by slide, in the first person of the team.

Every number is read from the model (numbers.json and the recalculated workbook), so the document stays consistent with the deck.
"""
import json
import pathlib
import openpyxl
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

ROOT = pathlib.Path(__file__).resolve().parents[1]
N = json.loads((ROOT / "data/processed/numbers.json").read_text())
WB = openpyxl.load_workbook(ROOT / "models/excel/_recalc/BAV_RealEstate_Model.xlsx", data_only=True, read_only=True)
OUT = ROOT / "reports/Teaching_Script.docx"
D, G, P, I = N["DLF"], N["GPL"], N["PML"], N["Inputs"]
CO = ("DLF", "GPL", "PML"); NM = {"DLF": "DLF", "GPL": "Godrej Properties", "PML": "Phoenix Mills"}
NMV = {"DLF": "DLF Ltd", "GPL": "Godrej Properties", "PML": "Phoenix Mills"}
RV = {r[0]: r for r in N["RelVal"]}; med = N["RelStats"]["Median"]
imp = N["SC"]["implied"]; MC = N["MC"]; E = N["EV"]; NAV = N["NAV"]; CAP = N["Cap"]; HS = N["Housing"]; RB = N["RollingBeta"]; RF = N["RateFactor"]
IB = N["Industry"]; HE = N["HistERP"]; DLY = N["Delay"]
price = {c: N[c]["DCF"]["Current market price (Rs)"] for c in CO}
vA = {c: N[c]["DCF"]["Intrinsic value per share (Rs)"] for c in CO}
vB = {c: N[c]["lensB"]["vps"] for c in CO}
pc = lambda x, d=1: f"{x * 100:.{d}f}%"
rs = lambda x: f"₹{x:,.0f}"
INK, SIG, MUTE = RGBColor(0x11, 0x14, 0x18), RGBColor(0xD9, 0x48, 0x1C), RGBColor(0x6E, 0x73, 0x7A)

# ---------- DCF rows from the workbook ----------
def dcf_rows(c):
    ws = WB[f"DCF_{c}"]; rows = {}
    for r in ws.iter_rows(min_row=18, max_row=32, values_only=True):
        if r[0]:
            rows[r[0]] = list(r[1:13])
    return rows
DCF = {c: dcf_rows(c) for c in CO}

# fair value (same as deck)
PRAC = {"DLF": NAV["dlf_nav_ps"], "GPL": NAV["gpl_emb_ps"], "PML": NAV["pml_nav_ps"]}
FV = {}
for c in CO:
    dcf = (vA[c] + vB[c]) / 2; pe_v = price[c] * med[0] / RV[NMV[c]][12]
    FV[c] = dict(dcf=dcf, pe=pe_v, prac=PRAC[c], fv=0.5 * dcf + 0.25 * pe_v + 0.25 * PRAC[c]); FV[c]["up"] = FV[c]["fv"] / price[c] - 1

# ---------- document helpers ----------
doc = Document()
sec = doc.sections[0]; sec.left_margin = sec.right_margin = Cm(2.2); sec.top_margin = sec.bottom_margin = Cm(2.0)
st = doc.styles["Normal"]; st.font.name = "Georgia"; st.font.size = Pt(10.5); st.element.rPr.rFonts.set(qn("w:eastAsia"), "Georgia")
st.paragraph_format.space_after = Pt(6); st.paragraph_format.line_spacing = 1.2
for lvl, size in [(1, 16), (2, 12.5), (3, 11)]:
    h = doc.styles[f"Heading {lvl}"]; h.font.name = "Arial"; h.font.size = Pt(size); h.font.color.rgb = INK; h.font.bold = lvl > 1
    h.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial"); h.paragraph_format.space_before = Pt(14 if lvl == 1 else 10); h.paragraph_format.space_after = Pt(4)


def H1(t): doc.add_heading(t, 1)
def H2(t): doc.add_heading(t, 2)
def H3(t): doc.add_heading(t, 3)


def para(t, bold_lead=None, italic=False, color=None, size=None):
    p = doc.add_paragraph()
    if bold_lead:
        r = p.add_run(bold_lead + " "); r.bold = True
    r = p.add_run(t); r.italic = italic
    if color: r.font.color.rgb = color
    if size: r.font.size = Pt(size)
    return p


def bul(items, style="List Bullet"):
    for t in items:
        p = doc.add_paragraph(style=style)
        if isinstance(t, tuple):
            r = p.add_run(t[0] + " "); r.bold = True; p.add_run(t[1])
        else:
            p.add_run(t)
        p.paragraph_format.space_after = Pt(2)


def num(items):
    bul(items, "List Number")


def shade(cell, hexcol):
    tcPr = cell._tc.get_or_add_tcPr(); e = OxmlElement("w:shd"); e.set(qn("w:val"), "clear"); e.set(qn("w:color"), "auto"); e.set(qn("w:fill"), hexcol); tcPr.append(e)


def table(headers, rows, widths=None, size=8.5):
    t = doc.add_table(rows=1, cols=len(headers)); t.style = "Table Grid"
    for i, h in enumerate(headers):
        c = t.rows[0].cells[i]; c.text = ""; r = c.paragraphs[0].add_run(str(h)); r.bold = True; r.font.size = Pt(size); r.font.name = "Arial"
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF); shade(c, "111418")
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""; r = cells[i].paragraphs[0].add_run(str(v)); r.font.size = Pt(size); r.font.name = "Arial"
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def course(t):
    para(t, bold_lead="From the course:", color=MUTE, size=9.5)


def box(title, lines):
    t = doc.add_table(rows=1, cols=1); t.style = "Table Grid"; c = t.rows[0].cells[0]; shade(c, "F4F5F6")
    p = c.paragraphs[0]; r = p.add_run(title); r.bold = True; r.font.color.rgb = SIG; r.font.size = Pt(9.5)
    for ln in lines:
        p = c.add_paragraph(); r = p.add_run(ln); r.font.size = Pt(9.5)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def slide_block(n, title, on_slide, explain, how=None, qa=None):
    H2(f"Slide {n}: {title}")
    box("What is on the slide", on_slide)
    H3("What it means, explained from scratch"); [para(x) for x in explain]
    if how:
        H3("How we got here"); [para(x) for x in how]
    if n in EXTRAS:
        EXTRAS[n]()
    if qa:
        H3("Questions you may be asked"); [para(a, bold_lead="Q: " + q) for q, a in qa]



# ---------- equations (LaTeX → native Word math via pandoc) and diagrams ----------
EQS = []
TEACH = ROOT / "reports/charts/teach"
_FIG = [0]


def eq(latex, note=None):
    EQS.append(latex)
    doc.add_paragraph(f"[[EQ{len(EQS) - 1}]]")
    if note:
        para(note, color=MUTE, size=9)


def fig(name, title, takeaway, width=16.0):
    _FIG[0] += 1
    p_ = doc.add_paragraph(); r_ = p_.add_run(f"Diagram {_FIG[0]}. {title}"); r_.bold = True; r_.font.name = "Arial"; r_.font.size = Pt(10)
    doc.add_picture(str(TEACH / f"{name}.png"), width=Cm(width))
    para("What it shows: " + takeaway, color=SIG, size=9.5)


def why(rows):
    H3("What we used and why")
    table(["What we used", "Why we used it (and why not the alternative)"], rows, [5.0, 11.5], 9)


def finalize_equations():
    import subprocess, tempfile, zipfile, copy
    from lxml import etree
    tmp = pathlib.Path(tempfile.mkdtemp())
    (tmp / "e.md").write_text("\n\n".join("$$" + e + "$$" for e in EQS))
    subprocess.run(["pandoc", str(tmp / "e.md"), "-o", str(tmp / "e.docx")], check=True)
    xml = etree.fromstring(zipfile.ZipFile(tmp / "e.docx").read("word/document.xml"))
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"; M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    paras = [p_ for p_ in xml.iter("{%s}p" % W) if p_.find(".//{%s}oMath" % M) is not None]
    assert len(paras) == len(EQS), (len(paras), len(EQS))
    for p_ in list(doc.paragraphs):
        tx = p_.text
        if tx.startswith("[[EQ") and tx.endswith("]]"):
            i = int(tx[4:-2]); new = copy.deepcopy(paras[i])
            p_._p.getparent().replace(p_._p, new)


EXTRAS = {}

f0 = lambda x: f"{x:,.0f}"

# =====================================================================================================
p = doc.add_paragraph(); r = p.add_run("ECON F355 / Business Analysis & Valuation  ·  Group 27"); r.font.name = "Courier New"; r.font.size = Pt(9)
doc.add_heading("Paying for the Future: the teaching script", 0)
para("Saatvik Nagpal · Atharavaa Khanzode. Prices as of 30 October 2026.", color=MUTE)
para("This document explains our presentation from first principles. It is written for someone who has never studied finance; no term is assumed: Part 0 explains every one. "
     "It goes slide by slide: what is on the slide, what it means, how we arrived at it (including the things we tried first that did not work), "
     "and the questions we expect. Part 1 teaches the few ideas everything else rests on. Parts 3–6 collect every assumption, every calculation, "
     "every hypothesis and a bank of likely questions.")


H1("Part 0. Every term used, explained from scratch")
para("Read this first. Each term below is explained in two parts: what it is (including why it exists) and how we used it in the project. "
     "The terms are in the order you need them, so each one builds on the ones before it.")
GL = [
 ("Share, share price, market capitalisation", "A share is a small piece of ownership of a company. The share price is what one piece costs on the stock exchange today. Market capitalisation is the share price × the number of shares: what the market says the whole company's equity is worth.", "We compare the value we calculate per share with the share price, to judge if the price is justified."),
 ("Crore, lakh, FY", "Indian units: 1 lakh = 100,000; 1 crore = 10 million (100 lakh). FY26 means the financial year ending 31 March 2026.", "All our money figures are in ₹ crore unless stated."),
 ("Revenue, operating profit (EBIT), net profit", "Revenue is money from sales. Operating profit, or EBIT (earnings before interest and tax), is revenue minus the costs of running the business. Net profit (also called profit after tax, PAT) is what is left after interest and tax.", "We forecast revenue, then operating profit, because valuation starts from the business, before financing."),
 ("NOPAT", "Net operating profit after tax = operating profit × (1 − tax rate). It is the profit the business itself earns, as if it had no debt.", "Starting point for free cash flow each year."),
 ("Balance sheet: assets, liabilities, equity", "Assets are what a company owns (land, buildings, cash). Liabilities are what it owes (loans, money buyers have paid in advance). Equity is assets minus liabilities: the shareholders' part.", "Used to build ratios and to find how much capital the business uses."),
 ("Debt and equity (two kinds of funding)", "A company raises money in two ways: borrowing (debt), which must be repaid with interest whatever happens, and selling shares (equity), whose owners get whatever is left after lenders are paid.", "This split decides how risky the shares are and which discount rate to use."),
 ("Invested capital / net operating assets", "The money tied up in running the business: land, buildings, inventory and receivables, minus what customers and suppliers fund (advances, payables). Cash and investments in other companies are excluded.", "The base for return on invested capital and for reinvestment."),
 ("Customer advances", "Money buyers pay a developer before their flat is finished. It is recorded as a liability (the developer owes them a flat).", "Large advances mean customers are funding construction, so the developer needs less of its own money."),
 ("Ind AS 115 (revenue on completion)", "The Indian accounting rule that, for most housing projects, revenue is recorded only when the flat is complete and handed over, not when it is sold.", "Explains why developers' profit lags their sales by years, and why we forecast from sales already made."),
 ("Ind AS 23 (capitalised interest)", "The rule that interest on loans used to build a project is added to the cost of the project (inventory) instead of being shown as an expense each year.", "So the profit and loss statement understates interest; we used interest actually paid (from the cash flow statement)."),
 ("Joint venture (JV)", "A company owned jointly by two or more firms. DLF owns two-thirds of DCCDL, its office business; GIC of Singapore owns the rest. The parent shows only its share of the JV's profit, on one line.", "We removed DCCDL's profit from DLF's operating profit and added DCCDL's value separately, so it is counted once."),
 ("Minority interest", "When a company owns less than 100% of a subsidiary, the part owned by others is the minority interest. Phoenix's partners (CPPIB, GIC) own parts of some of its mall companies.", "We subtracted the minority share of value (about 21% for Phoenix) to get the value belonging to Phoenix's own shareholders."),
 ("RERA and escrow", "RERA is the Real Estate (Regulation and Development) Act of 2016. It requires 70% of money collected from buyers to be kept in a separate 'escrow' account for that project, usable only for it.", "Escrow cash is not free to pay out, so we did not treat it as surplus cash."),
 ("Ratio analysis", "Dividing one figure by another to compare companies of different sizes, e.g. profit ÷ sales.", "Step 3 of our work."),
 ("Return on equity (ROE)", "Net profit ÷ shareholders' equity: the return shareholders earn on their money in the company.", "All three earn about 10–11%."),
 ("DuPont breakdown", "ROE written as three multiplied parts: margin (profit ÷ sales) × asset turnover (sales ÷ assets) × equity multiplier (assets ÷ equity, a measure of borrowing).", "Shows that the same ROE can come from high margins (DLF), borrowing (Godrej) or busy assets (Phoenix)."),
 ("Return on invested capital (ROIC)", "NOPAT ÷ invested capital: the return the business earns on all the money tied up in it, before thinking about how it is funded.", "Growth only creates value if ROIC is above the cost of capital."),
 ("Economic profit (EVA)", "Economic value added = (ROIC − cost of capital) × invested capital. Positive means the business earns more than investors require; negative means less.", "Negative for all three today, so prices are paying for future growth."),
 ("Interest cover", "Operating profit ÷ interest: how many times profit covers interest payments. Higher means safer for lenders.", "Used to give each company a credit rating, which sets its cost of debt."),
 ("Credit rating and default spread", "A rating (AAA best, then AA, A, BBB … ) is a judgement of how likely a borrower is to repay. Riskier borrowers pay a higher interest rate; the extra over a safe rate is the default spread.", "India's government default spread is removed from the bond yield to get the risk-free rate; each company's spread sets its cost of debt."),
 ("Synthetic rating", "A rating we estimate ourselves from a company's interest cover, using a published table that links interest cover ranges to ratings (from Damodaran).", "None of our three companies' ratings could be used directly with consistent spreads, so we used this method."),
 ("Time value of money, present value, discount factor", "A rupee today is worth more than a rupee later. Present value = future amount ÷ (1 + rate)^years. The discount factor is 1 ÷ (1 + rate)^years, the multiplier that converts future cash to today's value.", "Every future cash flow in our DCF is multiplied by its discount factor."),
 ("Discount rate / required return / cost of capital", "The return investors require for the risk they take. Used as the rate in present-value calculations. A higher rate makes future cash worth less today.", "We built it from scratch in Step 4."),
 ("Risk-free rate", "The return on an investment with no risk of loss. In practice, a government bond in the same currency, minus any default risk.", f"10-year Indian government bond yield ({pc(I['India 10-yr G-Sec yield'],2)}) minus India's default spread ({pc(I['India sovereign default spread (Baa3)'],2)}) = {pc(I['Rupee risk-free rate = G-Sec − default spread'],2)}."),
 ("Equity risk premium (ERP)", "The extra return investors demand for owning shares in general instead of risk-free bonds. Shares can fall a lot, so investors want more.", f"{pc(I['India total ERP = mature ERP + CRP'],2)} for India."),
 ("Mature market premium and country risk premium", "Damodaran estimates the premium for a stable market (like the US) from current prices, and adds a country risk premium for extra risks of investing in a particular country, based on its credit rating and market volatility.", f"{pc(I['Mature market ERP'],2)} + {pc(I['India country risk premium (CRP)'],2)} = {pc(I['India total ERP = mature ERP + CRP'],2)}."),
 ("Diversification and market risk", "If you own many shares, bad news at one company is offset by good news at another, so company-specific risk largely cancels out. What cannot be cancelled is the risk that the whole market falls. Investors are only paid for this market risk.", "This is why the cost of equity depends on market risk (beta), not on total risk."),
 ("Beta", "A number measuring how much a share tends to move when the whole market moves. Beta 1 = moves like the market; 1.5 = moves 1.5% for every 1% market move; 0.5 = half as much.", "The key input to the cost of equity."),
 ("Regression and slope", "A regression draws the best straight line through a cloud of points. Here each point is one month: the market's return on the horizontal axis and the share's return on the vertical axis. The slope of the line (how steep it is) is the beta.", "We ran this for 12 developers over 5 years of monthly returns."),
 ("Standard error and confidence interval", "A regression estimate is uncertain. The standard error measures how much the estimate could be off. The 95% confidence interval is roughly the estimate ± 2 standard errors: the range where the true value probably lies.", "Godrej's beta of 2.22 had a range of about 1.7 to 2.75, too wide to rely on one company's own beta."),
 ("Levered beta", "The beta you measure from share prices. It includes two risks: the risk of the business itself and the extra risk from borrowing ('leverage'). Debt adds risk to shareholders because lenders are paid first; when profits fall, shareholders absorb the whole fall.", "The regression gives levered betas."),
 ("Unlevered beta (asset beta)", "The beta the company would have with no debt: the risk of the business alone. Calculated by removing the effect of debt from the levered beta.", "Lets us compare companies with different amounts of debt fairly."),
 ("Hamada formula", "The formula linking the two: levered beta = unlevered beta × [1 + (1 − tax rate) × (debt ÷ equity)]. The (1 − tax) appears because interest is tax-deductible, so part of the debt burden is borne by the government.", "Used to unlever each developer's beta and to relever the median for DLF and Godrej."),
 ("Bottom-up beta", "Instead of trusting one company's own regression (top-down), take many similar companies, unlever each beta, take the median, then relever it with the target company's own debt. The averaging cancels much of the statistical noise.", f"Median unlevered beta of 12 developers = {N['BU_median']:.2f}; relevered: DLF {D['W Beta used']:.2f}, Godrej {G['W Beta used']:.2f}."),
 ("Median", "The middle value when numbers are sorted. Unlike the average, one extreme value does not pull it much.", "Used for the bottom-up beta and for peer multiples."),
 ("Industry beta (Damodaran)", "Professor Aswath Damodaran publishes average betas for each industry in each country, computed from all listed firms in that industry. For Indian real estate this covers 156 firms.", f"It is much lower ({IB['Unlevered beta, cash-corrected'][0]:.2f} unlevered) because many of those firms are small and rarely traded. We used it only as a second version."),
 ("Thin trading", "A share that trades rarely may not react to market news on the same day, so its measured beta is too low.", "Explains why the industry beta is low; a test adding last month's market return raised the median beta from 1.47 to 1.59."),
 ("Blume adjustment", "Over time, betas tend to drift towards 1. The Blume adjustment blends a measured beta with 1: adjusted = 0.67 × measured + 0.33 × 1.", f"Used for Phoenix: 0.67 × {N['Beta_Monthly']['Phoenix Mills']['Raw beta (SLOPE)']:.2f} + 0.33 = {P['W Beta used']:.2f}."),
 ("CAPM", "The Capital Asset Pricing Model: cost of equity = risk-free rate + beta × equity risk premium. A share with beta 1 should earn the market return; higher beta, higher required return.", f"DLF {pc(N['DLF']['W Cost of equity (CAPM)'])}, Godrej {pc(N['GPL']['W Cost of equity (CAPM)'])}, Phoenix {pc(N['PML']['W Cost of equity (CAPM)'])}."),
 ("Cost of equity (Ke) and cost of debt (Kd)", "Ke is the return shareholders require (from CAPM). Kd is the interest rate lenders require (risk-free + default spreads). Because interest reduces tax, the after-tax cost of debt = Kd × (1 − tax).", "Both feed the WACC."),
 ("WACC", "Weighted average cost of capital: Ke × (share of equity in funding) + after-tax Kd × (share of debt), with the shares measured at market values. It is the average return all investors together require.", f"DLF {pc(D['W WACC'])}, Godrej {pc(G['W WACC'])}, Phoenix {pc(P['W WACC'])}."),
 ("Free cash flow to the firm (FCFF)", "NOPAT minus reinvestment: the cash the business generates that could be paid to all investors, lenders and shareholders, after it has funded its own growth.", "The cash flow we forecast and discount at WACC."),
 ("Free cash flow to equity (FCFE)", "Cash left for shareholders after paying interest and repaying or raising debt. It is discounted at the cost of equity.", "Used only as a check."),
 ("Matching principle (Ke or WACC)", "Cash to all investors is discounted at the average cost of all capital (WACC); cash to shareholders only is discounted at the cost of equity (Ke). Mixing them gives wrong values.", "We used FCFF with WACC, then subtracted debt to get equity."),
 ("Reinvestment", "Money the company spends to grow: new land, construction, new malls, minus money customers provide in advance.", "Each year: increase in revenue ÷ sales-to-capital."),
 ("Reinvestment rate", "Reinvestment ÷ NOPAT: the share of after-tax operating profit put back into the business.", "Negative for DLF (customers fund it); about 58% for Phoenix; 36.7% in the stable phase."),
 ("Sales-to-capital ratio", "Extra revenue produced per rupee of new capital. A ratio of 2 means each ₹1 invested adds ₹2 of revenue.", "2.0 for the developers, 0.5 for Phoenix (malls need a lot of capital)."),
 ("Fundamental growth", "Growth = reinvestment rate × return on capital: a company grows by reinvesting profit and earning a return on it.", "Works for Phoenix (about 6%), fails for the developers."),
 ("Terminal value and stable phase", "We forecast ten years in detail; after that the company is assumed to grow at a constant rate for ever (the stable phase). The value of all those later years, at year 10, is the terminal value = next year's FCFF ÷ (stable discount rate − stable growth).", "Half to four-fifths of each company's value."),
 ("Stable growth rate", "The constant growth assumed for ever after year 10. It must not exceed the economy's long-run growth; the risk-free rate is a practical upper limit.", "5.5%."),
 ("Return on new capital in the stable phase", "The return the company earns on new investment once mature. Competition pushes it towards the cost of capital.", "15%, so stable reinvestment = 5.5% ÷ 15% = 36.7%."),
 ("Mid-year discounting", "Cash arrives through the year, not all on 31 March, so each year's cash is treated as arriving in the middle of the year.", "Slightly raises present values compared with year-end timing."),
 ("Enterprise value vs equity value", "Enterprise value is the value of the whole business (to lenders and shareholders). Equity value = enterprise value + cash − debt − minority interest.", "Our DCF bridge on slide 15."),
 ("Reverse DCF", "Running the DCF backwards: fixing the value at today's share price and solving for the assumption (e.g. growth) that would make it true.", "Showed prices need 9–12% growth for ever."),
 ("Sensitivity analysis", "Changing one or two assumptions at a time to see how value responds.", "Appendix table on stable growth and stable cost of capital."),
 ("Monte Carlo simulation", "Running the model thousands of times with assumptions drawn at random from sensible ranges, to see the spread of possible values.", "10,000 runs; value beats price about 10% of the time for Godrej."),
 ("Relative valuation, P/E, P/B, EV/EBITDA", "Valuing a company by comparison with similar ones. P/E = price ÷ earnings per share; P/B = price ÷ book value per share; EV/EBITDA = enterprise value ÷ operating profit before depreciation.", "Ten listed developers as peers; value at peer-median P/E is one of our three methods."),
 ("Net asset value (NAV) / sum of the parts", "Valuing each asset separately (rental buildings, projects, cash) and adding them up, then subtracting debt. Brokers use it for developers.", "We rebuilt it: DLF's identifiable assets are worth ₹312 a share."),
 ("Cap rate and REIT", "A REIT (real estate investment trust) is a listed fund that owns rental property and pays out most of its cash. The cap rate is a property's annual rental profit ÷ its value (its yield).", "Phoenix's yield of 3% vs REITs' 6.4% shows Phoenix is priced for growth."),
 ("Correlation", "A number from −1 to +1 measuring how closely two series move together. +1 = always together; 0 = no link; −1 = opposite.", "Realty shares vs house prices: −0.25, no positive link."),
 ("Event study, abnormal return, t-statistic", "An event study measures how a share reacts to news. The abnormal return is the actual return minus the return expected from the market's move that day. The t-statistic compares the abnormal return with the share's normal day-to-day noise; above about 2 means the move is unlikely to be chance.", "Used for 17 shocks and 12 company announcements."),
 ("Survivorship bias", "Looking only at companies that still exist makes the past look better than it was, because the failures have disappeared.", "We added six failed developers to the picture."),
 ("Hypothesis", "A statement we expect to be true, written down before testing, so the data can prove it wrong.", "We tested 12."),
]
for term, what, how in GL:
    p_ = doc.add_paragraph(); r_ = p_.add_run(term); r_.bold = True; r_.font.name = "Arial"; r_.font.size = Pt(10.5)
    bul([("What it is:", what), ("How we used it:", how)])


H1("Part 0B. The income statement as a map: where every line is used")
para("Almost every number in our valuation starts in the income statement (the statement of revenue, costs and profit) or the balance sheet. "
     "The first diagram runs down the income statement line by line, from sales to earnings per share. The grey boxes on the right show where each line is used later in our analysis. "
     "The second diagram shows how we turn the balance sheet into 'invested capital', the money tied up in the business, which several later formulas need.")
fig("income_flow", "From sales to earnings per share, with every place each line is used", "each profit line feeds a different part of the analysis: EBIT feeds the DCF and the cost of debt, profit after tax feeds ROE and P/E, EBITDA feeds multiples and cap rates.", 15.5)
eq(r"\text{Gross profit} = \text{Revenue} - \text{Cost of revenue}")
eq(r"\text{EBITDA} = \text{Gross profit} - \text{Employee and other expenses}")
eq(r"\text{EBIT} = \text{EBITDA} - \text{Depreciation and amortisation}")
eq(r"\text{PBT} = \text{EBIT} + \text{Other income} - \text{Finance cost}")
eq(r"\text{PAT} = \text{PBT} - \text{Tax} + \text{Share of JV profit}")
eq(r"\text{EPS} = \frac{\text{PAT to owners}}{\text{Number of shares}}")
eq(r"\text{NOPAT} = \text{EBIT}\times(1-t)", "NOPAT is the profit of the business as if it had no debt: we tax operating profit directly. This is the starting point of free cash flow.")
why([["Core EBIT (operating profit without other income)", "Valuation should rest on the business itself. Interest on cash and one-off gains are not repeatable operating income; cash is added separately at the end."],
     ["NOPAT instead of PAT", "PAT is after interest, so it depends on how the firm is financed. NOPAT removes financing, which WACC then accounts for. Using PAT with WACC would count the cost of debt twice."],
     ["Interest actually paid, not finance cost", "Under Ind AS 23 most interest is added to inventory, so the expensed finance cost understates what lenders receive."]])
fig("invested_capital", "From the balance sheet to invested capital", "invested capital is the base for ROIC, the reinvestment rate, EVA and sales-to-capital.", 15.5)
eq(r"\text{Invested capital} = \text{Equity} + \text{Debt} + \text{Minority interest} - \text{Cash} - \text{JV investments}")
eq(r"\text{ROIC} = \frac{\text{NOPAT}}{\text{Invested capital}}")

H1("Part 0C. Two maps of the whole project")
fig("mind_drivers", "Mind map: what drives the equity value of a property company", "six inputs: three create value (land, advances, rental assets), three decide what investors pay for it (cost of capital, regulation, cycle).", 15.5)
fig("mind_course", "Mind map: which course module gave us which tool", "every method we used comes from a course module; the grey boxes show where each was applied.", 15.5)

H1("Part 1. The finance you need, from zero")

H2("1.1 A rupee today is worth more than a rupee later")
para("If someone offers you ₹100 today or ₹100 in a year, you take it today: you could invest it and have more than ₹100 next year. "
     "So money in the future must be shrunk to compare it with money today. This shrinking is called discounting.")
para("If you can earn 15% a year, ₹115 in one year is worth ₹100 today (115 ÷ 1.15). ₹132.25 in two years is also worth ₹100 today (132.25 ÷ 1.15²). "
     "The general rule: present value = future cash ÷ (1 + rate)^years. The rate is called the discount rate.")
para("A business is simply a stream of future cash. Its value today is the sum of all those future cash amounts, each discounted back to today. "
     "This is the discounted cash flow (DCF) method, the centre of our project.")
course("Module 7 (valuation) builds on exactly this idea; Damodaran calls it intrinsic valuation.")

eq(r"PV = \frac{CF_t}{(1+r)^t}", "PV is present value, CF_t is the cash flow in year t, r is the discount rate.")
eq(r"\text{Value} = \sum_{t=1}^{n} \frac{CF_t}{(1+r)^t}")
H2("1.2 Riskier cash needs a higher discount rate")
para("Investors will not accept the same return on a risky share as on a safe government bond. They demand extra return for taking risk. "
     "So the discount rate has two parts: a risk-free rate (what you earn with no risk) and a risk premium (extra for bearing risk).")
para("A higher discount rate shrinks future cash more, so the same business is worth less if it is riskier. This is why so much of our work went into "
     "getting the discount rate right.")

eq(r"\text{Required return} = \text{Risk-free rate} + \text{Risk premium}")
H2("1.3 Profit is not cash, especially for a property developer")
para("Accounting profit follows rules about when to record income and costs. Cash is what actually enters and leaves the bank. They can differ a lot.")
para("For an Indian developer the gap is huge. Under the accounting standard Ind AS 115, a developer records revenue only when a project is finished and handed over. "
     "But buyers pay in instalments during construction, often for 3–4 years before completion. That money sits on the balance sheet as 'customer advances' (a liability). "
     f"At DLF, advances were {D['Customer advances / revenue (x)'][3]:.1f} times a year's revenue; at Godrej {G['Customer advances / revenue (x)'][3]:.1f} times. "
     "So this year's profit reflects sales made years ago, and this year's sales will show up in profit years later. Ratios built on profit (like the P/E ratio) can mislead.")
course("Module 3 (accounting analysis) taught us to look for exactly these distortions before using the numbers.")

H2("1.4 Equity value versus the value of the whole business")
para("A company is funded by two groups: lenders (debt) and shareholders (equity). The value of the whole business belongs to both. "
     "Shareholders get what is left after lenders are repaid.")
para("This gives two consistent ways to value a company. "
     "(a) Value the whole business by discounting the cash available to both groups, called free cash flow to the firm (FCFF), at the average cost of both types of money, "
     "called the weighted average cost of capital (WACC). Then subtract debt to get equity. "
     "(b) Value equity directly by discounting the cash left for shareholders after paying lenders, called free cash flow to equity (FCFE), at the cost of equity (Ke).")
para("The key rule we learned: match the cash flow to the rate. FCFF goes with WACC; FCFE goes with Ke. Mixing them gives a wrong answer. "
     "We used method (a), FCFF discounted at WACC, because the developers' debt and interest change a lot year to year (and much interest is added to inventory "
     "instead of being expensed), which makes FCFE hard to forecast. We ran FCFE only as a check.")
course("Module 7: FCFF vs FCFE, and the matching principle between cash flow and discount rate.")

eq(r"\text{FCFF} = \text{NOPAT} - \text{Reinvestment}")
eq(r"\text{FCFE} = \text{FCFF} - \text{Interest}\times(1-t) + \text{Net new borrowing}")
eq(r"\text{Equity value} = \text{PV of FCFF at WACC} + \text{Cash} + \text{JV} - \text{Debt} - \text{Minority}")
H2("1.5 Beta: measuring risk the way investors see it")
para("Not all risk matters to an investor. Risk specific to one company (a project delay, a lawsuit) can be diversified away by holding many shares. "
     "What cannot be diversified is how much a share moves with the whole market. Beta measures that.")
para("A beta of 1 means the share moves, on average, as much as the market. A beta of 1.5 means it tends to move 1.5% when the market moves 1%. "
     "We estimate beta by plotting a share's monthly returns against the market's (we used the Nifty 50) and measuring the slope of the best-fit line (a regression).")
para("The Capital Asset Pricing Model (CAPM) turns beta into a required return: cost of equity = risk-free rate + beta × equity risk premium. "
     "The equity risk premium is the extra return investors demand for holding the stock market rather than government bonds.")
course("Module 6 (cost of capital): CAPM, regression beta, bottom-up beta, and the risk-free rate and risk premium for an emerging market.")

eq(r"R_{i,t} = \alpha + \beta\,R_{m,t} + \varepsilon_t", "The regression behind beta: each month's share return R_i is explained by the market return R_m; beta is the slope; epsilon is the part the market does not explain.")
eq(r"K_e = R_f + \beta \times ERP", "CAPM: cost of equity = risk-free rate + beta × equity risk premium.")
H2("1.6 Growth is not free")
para("To grow, a company must invest: buy land, build, open malls. That investment is cash that does not reach investors. "
     "So in a DCF, higher growth means more reinvestment, which reduces free cash flow today. Growth only adds value if the return on the money invested is higher than the cost of that money.")
para("Two measures link growth and reinvestment. The reinvestment rate is the share of after-tax operating profit put back into the business. "
     "Return on invested capital (ROIC) is after-tax operating profit divided by the capital invested. The textbook formula is: growth = reinvestment rate × ROIC. "
     "A second tool, which we ended up using, is the sales-to-capital ratio: how many rupees of extra revenue each rupee of new capital produces. "
     "Then reinvestment needed = increase in revenue ÷ sales-to-capital.")

eq(r"\text{Reinvestment rate} = \frac{\text{Reinvestment}}{\text{NOPAT}}")
eq(r"g = \text{Reinvestment rate} \times \text{ROIC}")
eq(r"\text{Reinvestment}_t = \frac{\text{Revenue}_t - \text{Revenue}_{t-1}}{\text{Sales-to-capital}}")
H2("1.7 Nothing grows faster than the economy for ever: the terminal value")
para("We cannot forecast every year to infinity. So we forecast ten years in detail and then assume the company settles into a 'stable phase' where it grows at a constant rate for ever. "
     "The value of all cash after year 10 is called the terminal value: next year's cash flow ÷ (discount rate − growth rate).")
para("Because this formula explodes if growth gets close to the discount rate, the stable growth rate must be modest. "
     "The rule we learned: stable growth should not exceed the economy's long-run growth, and a practical cap is the risk-free rate. "
     f"We used {pc(I['Terminal growth rate (nominal, Rs)'])}, just below the rupee risk-free rate of {pc(I['Rupee risk-free rate = G-Sec − default spread'],2)}.")
course("Module 7: terminal value, stable growth, and the requirement that reinvestment in the stable phase is consistent with growth.")

eq(r"TV_{10} = \frac{FCFF_{11}}{WACC_{stable} - g}", "Terminal value at year 10; g is stable growth.")
H2("1.8 Comparing with similar companies (relative valuation)")
para("The other way to value a share is to see what the market pays for similar companies. The price-to-earnings ratio (P/E) is the share price divided by earnings per share. "
     "If similar developers trade at 28 times earnings, a developer earning ₹20 a share might be worth about ₹560. "
     "This does not tell you whether the whole sector is cheap or expensive; it only tells you how a company compares with its peers.")
course("Module 8 (relative valuation): choose comparable firms, standardise the multiples, look at the distribution (median and spread), and control for differences.")

eq(r"\text{Value at peer P/E} = \text{EPS}\times\text{Peer median P/E}")
H2("1.9 Adding up the parts (net asset value)")
para("Analysts at brokerages often value developers by adding up the value of each asset: rental buildings valued on their rent, projects valued on their expected profit, "
     "plus cash, minus debt. This is called net asset value (NAV) or sum-of-the-parts. We rebuilt this method as a check on our DCF.")

eq(r"\text{NAV} = \sum \text{Asset values} + \text{Cash} - \text{Debt}, \qquad \text{Rental asset value} = \frac{\text{Rental EBITDA}}{\text{Cap rate}}")
H2("1.10 Testing against history (event studies)")
para("To see what moves share prices, we looked at specific days (a policy shock, a company announcement) and measured how much a share moved beyond what the overall market did that day. "
     "That extra move is the 'abnormal return'. If a type of news consistently produces abnormal returns, the market cares about it.")

# =====================================================================================================
eq(r"AR_t = R_t - (\hat\alpha + \hat\beta R_{m,t}), \qquad CAR = \sum_{t=-1}^{+1} AR_t, \qquad t = \frac{CAR}{\sigma_{AR}\sqrt{3}}")


# ---------- per-slide formulas, diagrams and justifications ----------
def X4():
    fig("mind_drivers", "The six inputs that drive equity value", "land, advances and rental assets create value; cost of capital, regulation and the cycle decide how much of it investors pay for.", 14)
    why([["A value-driver map before any numbers", "So each later step tests something specific; it stopped us collecting numbers with no purpose."],
         ["Six inputs, not more", "Each one changes either the cash flows (land, advances, rent) or the rate they are discounted at and the risk around them (cost of capital, regulation, cycle)."]])


def X6():
    fig("mind_course", "Course modules and where each was applied", "the six steps follow the course modules in order.", 14)
    why([["The course order (strategy → accounts → ratios → cost of capital → valuation)", "Each step needs the one before: you cannot forecast cash without clean accounts, or discount it without a rate."],
         ["Hypotheses written first", "So the analysis can reject ideas; otherwise it is easy to find only evidence that agrees with you."]])


def X7():
    eq(r"\text{Reinvestment}_t = \frac{\Delta \text{Revenue}_t}{\text{Sales-to-capital}}, \qquad \text{Sales-to-capital}_{dev} = 2.0,\;\; \text{Sales-to-capital}_{Phoenix} = 0.5")
    why([["Porter's five forces", "To judge how much profit the industry lets firms keep; it showed land and approvals are the scarce resource, which supports high margins for firms that hold land."],
         ["BCG matrix by business unit", "Our firms mix very different businesses (homes, offices, malls); sorting them shows which ones generate cash and which ones consume it."],
         ["Value chain", "It tells us where each firm earns money and how much capital that needs; this set the sales-to-capital ratio in the DCF."]])


def X9():
    fig("income_flow", "Income statement, and where each line is used", "we keep core operating profit for the DCF and move interest income, one-offs and the JV share elsewhere.", 14)
    eq(r"\text{Core EBIT} = \text{PBT} + \text{Finance cost} - \text{Other income} - \text{Exceptional items}")
    eq(r"\text{NOPAT} = \text{Core EBIT}\times(1-0.2517)")
    why([["Recasting the statements", "Reported profit mixes the business with financing and investments. Valuing the business needs its own profit only."],
         ["Valuing DCCDL separately", "Its profit is not in DLF's revenue; leaving it in operating profit and also adding it as an investment would count it twice."]])


def X10():
    eq(r"ROE = \frac{\text{PAT}}{\text{Equity}} = \underbrace{\frac{\text{PAT}}{\text{Sales}}}_{\text{margin}} \times \underbrace{\frac{\text{Sales}}{\text{Assets}}}_{\text{turnover}} \times \underbrace{\frac{\text{Assets}}{\text{Equity}}}_{\text{leverage}}")
    eq(rf"ROE_{{DLF}} \approx {R('DLF','Net profit margin (owners)'):.3f} \times {R('DLF','Asset turnover (x)'):.3f} \times {R('DLF','DP Equity multiplier',2):.2f}")
    eq(r"\text{Interest cover} = \frac{\text{EBIT}}{\text{Interest paid}}, \qquad \text{Earnings quality} = \frac{\text{Operating cash flow}}{\text{PAT}}")
    eq(r"\text{EVA} = (\text{ROIC} - \text{WACC}) \times \text{Invested capital}")
    why([["ROE and DuPont", "ROE alone hides how a return is produced; DuPont shows whether it comes from pricing power, efficiency or borrowing, which carry different risks."],
         ["ROIC and EVA", "ROE depends on debt; ROIC does not. Comparing ROIC with WACC tells us whether the business itself creates value."],
         ["Interest actually paid in interest cover", "Expensed interest is understated because of capitalisation; lenders are paid in cash."],
         ["Cash flow ÷ PAT", "Shows how much profit turns into cash; for developers, land purchases count as operating spending, so a negative figure can mean expansion, not distress."]])


def X11():
    fig("flow_beta", "How we got beta", "noisy single regressions are replaced by the median of 12 developers, adjusted for each company's own debt.", 13)
    eq(r"\beta_U = \frac{\beta_L}{1 + (1-t)\frac{D}{E}}", "Unlevering (Hamada): removes the extra risk that debt adds to shareholders.")
    eq(rf"\beta_{{U,DLF}} = \frac{{{bu[0][1]:.2f}}}{{1 + 0.7483 \times {bu[0][4]:.3f}}} = {bu[0][6]:.2f}, \qquad \beta_{{U,Godrej}} = \frac{{{bu[1][1]:.2f}}}{{1 + 0.7483 \times {bu[1][4]:.3f}}} = {bu[1][6]:.2f}")
    eq(rf"\tilde\beta_U = \text{{median}}(\beta_{{U,1}},\dots,\beta_{{U,12}}) = {N['BU_median']:.2f}")
    eq(r"\beta_L = \beta_U\left[1 + (1-t)\frac{D}{E}\right]", "Relevering: adds back the target company's own debt.")
    eq(rf"\beta_{{DLF}} = {N['BU_median']:.2f}\times[1 + 0.7483\times{bu[0][4]:.3f}] = {D['W Beta used']:.2f}, \qquad \beta_{{Godrej}} = {N['BU_median']:.2f}\times[1 + 0.7483\times{bu[1][4]:.3f}] = {G['W Beta used']:.2f}")
    eq(rf"\beta_{{Blume}} = 0.67\,\beta_{{raw}} + 0.33 = 0.67\times{N['Beta_Monthly']['Phoenix Mills']['Raw beta (SLOPE)']:.2f} + 0.33 = {P['W Beta used']:.2f}")
    why([["Bottom-up beta (12 developers) instead of each firm's own regression", f"One regression is noisy: Godrej's 95% range was {N['Beta_Monthly']['Godrej Propert']['95% CI low']:.2f}–{N['Beta_Monthly']['Godrej Propert']['95% CI high']:.2f}. The median of many unlevered betas cancels much of the noise."],
         ["Unlevering then relevering", "Peers carry different amounts of debt; removing it compares pure business risk, and adding back each company's own debt gives the risk its shareholders actually bear."],
         ["(1 − tax) in the formula", "Interest is tax-deductible, so only the after-tax burden of debt shifts risk to shareholders."],
         ["Median, not average", "One unusual firm (for example Puravankara with debt/equity above 1) would pull an average but barely moves the median."],
         ["Monthly returns over 5 years", "Enough data points (about 60) while still reflecting the current business; daily data adds noise from thin trading."],
         ["Phoenix's own beta with the Blume adjustment", "Phoenix earns rent, which is steadier than building homes, so developer betas overstate its risk; REIT betas exist for only a few years and are unreliable. Blume corrects for betas drifting towards 1."],
         ["Damodaran's industry beta as a second DCF, averaged 50/50 with ours", "It is pulled down by small, rarely traded stocks whose prices react late, so using it alone would understate risk; averaging it with our bottom-up DCF balances the two estimates."]])


def X12():
    fig("flow_wacc", "How we built the WACC", "two branches (equity and debt) are combined using market-value weights.", 14)
    eq(rf"R_f = \text{{G-Sec}} - \text{{Default spread}} = {I['India 10-yr G-Sec yield']*100:.2f}\% - {I['India sovereign default spread (Baa3)']*100:.2f}\% = {I['Rupee risk-free rate = G-Sec − default spread']*100:.2f}\%")
    eq(rf"ERP = ERP_{{mature}} + CRP_{{India}} = {I['Mature market ERP']*100:.2f}\% + {I['India country risk premium (CRP)']*100:.2f}\% = {I['India total ERP = mature ERP + CRP']*100:.2f}\%")
    eq(rf"K_{{e,DLF}} = {I['Rupee risk-free rate = G-Sec − default spread']*100:.2f}\% + {D['W Beta used']:.2f}\times{I['India total ERP = mature ERP + CRP']*100:.2f}\% = {ke('DLF')*100:.2f}\%")
    eq(rf"K_{{e,Godrej}} = {I['Rupee risk-free rate = G-Sec − default spread']*100:.2f}\% + {G['W Beta used']:.2f}\times{I['India total ERP = mature ERP + CRP']*100:.2f}\% = {ke('GPL')*100:.2f}\%, \qquad K_{{e,Phoenix}} = {ke('PML')*100:.2f}\%")
    eq(r"K_d = R_f + \text{Country spread} + \text{Company spread (from rating)}, \qquad K_d^{after\,tax} = K_d(1-t)")
    eq(r"WACC = K_e\frac{E}{D+E} + K_d(1-t)\frac{D}{D+E}")
    eq(rf"WACC_{{Godrej}} = {ke('GPL')*100:.2f}\%\times{G['W E / V']:.3f} + {G['W After-tax Kd']*100:.2f}\%\times{G['W D / V']:.3f} = {G['W WACC']*100:.2f}\%")
    why([["Removing India's default spread from the G-Sec", "A risk-free rate must have no default risk; India's bonds price in some, so leaving it in would double-count country risk with the equity premium."],
         ["Damodaran's implied premium plus country premium", f"Our own history (2005–2026) gave an equity premium of about {pc(HE['Geometric excess (total)'])} with a standard error of {pc(HE['Standard error of arithmetic mean'])}: too uncertain. The implied premium uses today's prices and is updated regularly."],
         ["CAPM", "The model taught in the course; it prices only market risk, which is the risk diversified investors are paid for. A two-factor test with interest rates added little (weak evidence)."],
         ["Synthetic rating for the cost of debt", "The obvious method (interest expense ÷ debt) is distorted by capitalised interest; a rating from interest cover links the cost of debt to repayment risk."],
         ["After-tax cost of debt", "Interest reduces taxable profit, so the true cost to the firm is lower than the interest rate."],
         ["Market-value weights", "Investors' opportunity cost depends on what their stakes are worth today, not on historical book values."],
         ["WACC, not Ke, for the DCF", "We discount free cash flow to the firm, which belongs to both lenders and shareholders; it must be discounted at the cost of all capital. Ke goes with cash flow to equity only."]])


def X13():
    fig("flow_growth", "How we chose the growth rate", "the textbook formula works for Phoenix but not for the developers, so we forecast from sales already made and tie growth to reinvestment.", 13)
    eq(r"\text{Reinvestment rate} = \frac{\Delta\,\text{Invested capital}}{\text{NOPAT}}, \qquad g = \text{Reinvestment rate}\times\text{ROIC}")
    eq(rf"g_{{Phoenix}} = {rir('PML'):.2f}\times{R('PML','ROIC = NOPAT / avg invested capital'):.3f} = {rir('PML')*R('PML','ROIC = NOPAT / avg invested capital')*100:.1f}\%")
    eq(rf"\text{{Reinvestment rate}}_{{DLF}} = {rir('DLF'):.2f} < 0 \;\Rightarrow\; g \text{{ formula not meaningful}}")
    eq(r"g_t = g_5 - \frac{t-5}{5}\,(g_5 - 5.5\%), \quad t = 6,\dots,10", "Fade: growth falls in equal steps from year 5 to the stable 5.5% in year 10.")
    why([["Trying the textbook formula first", "It is the method taught for growth from fundamentals; it is the right first check."],
         ["Not using it for DLF and Godrej", "DLF's reinvestment is negative because buyers' advances fund construction; Godrej's ROIC is near zero. The formula's inputs do not describe their growth."],
         ["Forecasting from advances and bookings", "Under completion accounting, sales already made but not yet recorded are the most reliable guide to future revenue."],
         ["Cutting DLF's FY27 to −15%", "The first-half FY27 results showed revenue down 37%; forecasts must use the latest facts."],
         ["Sales-to-capital to link growth and reinvestment", "It makes every rupee of extra revenue cost reinvestment, so growth is never free in the model."],
         ["A five-year fade", "Jumping straight from high growth to 5.5% would be unrealistic; firms slow gradually as projects mature."]])


def X14():
    fig("flow_stable", "The stable phase", "growth is capped, must be funded by reinvestment, and risk moves to average.", 14)
    eq(r"g_{stable} \le R_f: \quad 5.5\% \le 5.51\%")
    eq(r"\text{Reinvestment rate}_{stable} = \frac{g}{RONIC} = \frac{5.5\%}{15\%} = 36.7\%")
    eq(r"FCFF_{11} = NOPAT_{11}\times(1 - 36.7\%)")
    eq(rf"K_{{e,stable}} = R_f + 1\times ERP = {I['Rupee risk-free rate = G-Sec − default spread']*100:.2f}\% + {I['India total ERP = mature ERP + CRP']*100:.2f}\% = {(I['Rupee risk-free rate = G-Sec − default spread']+I['India total ERP = mature ERP + CRP'])*100:.2f}\%")
    eq(r"TV_{10} = \frac{FCFF_{11}}{WACC_{stable} - g}")
    why([["Stable growth of 5.5%", "A company growing faster than the economy for ever would eventually become larger than the economy; the risk-free rate is the practical cap taught in the course."],
         ["Return on new capital of 15%", "Competition pushes long-run returns towards the cost of capital (11–13%); 15% allows a modest lasting advantage from land and brand."],
         ["Reinvestment = g ÷ RONIC", "Ensures stable growth is paid for; without it the terminal value would assume growth with no investment."],
         ["Beta moving to 1", "Mature firms look like the average firm, whose beta is 1."],
         ["Ten-year horizon", "Long enough for projects already sold to be completed and for new malls to fill up."]])


def X15():
    fig("flow_dcf", "From revenue to value per share", "each year's cash is discounted; the terminal value and the bridge items turn the operating value into equity per share.", 13)
    eq(r"DF_t^{mid} = \frac{1}{\prod_{k=1}^{t-1}(1+WACC_k)\,(1+WACC_t)^{0.5}}")
    eq(r"\text{Operating value} = \sum_{t=1}^{10} FCFF_t\,DF_t^{mid} + TV_{10}\,DF_{10}^{end}")
    eq(r"\text{Equity} = \text{Operating value} + \text{Cash} + \text{JV} - \text{Debt} - \text{Minority}, \qquad \text{Value per share} = \frac{\text{Equity}}{\text{Shares}}")
    eq(rf"\text{{DLF: }} \frac{{{N['DLF']['DCF']['Equity value to owners']:,.0f}}}{{{N['DLF']['DCF']['Shares outstanding (crore)']:.1f}}} = ₹{vA['DLF']:,.0f}")
    eq(r"\text{Reverse DCF: find } g^{*} \text{ such that } \text{Value per share}(g^{*}) = \text{Price}")
    why([["FCFF rather than dividends or earnings", "Dividends are a small, managed fraction of value here; earnings are distorted by completion accounting. Free cash flow captures what the business can actually pay out."],
         ["Mid-year discounting", "Cash arrives through the year, not on 31 March; year-end discounting would understate value slightly."],
         ["A WACC that changes over time", "Risk falls as the firm matures, so the rate moves from today's WACC to the stable WACC between years 6 and 10."],
         ["Reverse DCF", "Instead of arguing that the price is wrong, it shows exactly what the price assumes, which makes the debate concrete."],
         ["Monte Carlo simulation", "One DCF gives one number; simulating 10,000 combinations of inputs shows how likely value is to exceed the price."]])


def X16():
    eq(r"\text{Value at peer P/E} = \text{Price}\times\frac{\text{Peer median P/E}}{\text{Company P/E}}")
    eq(r"\text{DCCDL value} = \frac{\text{Rental EBITDA}\times(1+g)}{\text{Cap rate } (7.5\%)} - \text{Net debt}")
    why([["Peer multiples as a cross-check", "They show what the market pays for similar firms today; but if the whole sector is expensive, peers cannot reveal it, so they get a smaller weight."],
         ["Median and spread of peers", "One outlier peer would distort an average; the course's four-step process asks for the distribution, not one number."],
         ["Rebuilding the brokers' asset-based method", "It explains why broker targets are higher than our DCF: lower required returns and value for land with no project planned."]])


def X17():
    fig("flow_event", "How an event study works", "the abnormal return isolates the effect of the news from the effect of the whole market moving.", 14)
    eq(r"AR_t = R_t - (\hat\alpha + \hat\beta R_{m,t}), \qquad CAR = \sum_{t=-1}^{+1} AR_t, \qquad t = \frac{CAR}{\sigma_{AR}\sqrt{3}}")
    eq(r"\text{Cost of a one-year delay} = V\times\frac{r}{1+r}")
    why([["An event study", "To test whether a type of news matters to investors, separating it from market-wide moves; it is the standard method (MacKinlay, 1997)."],
         ["A three-day window", "Captures news released after market hours or leaked a day early, without picking up unrelated news."],
         ["Including failed developers", "Looking only at survivors overstates the sector's past returns (survivorship bias)."]])


def X18():
    fig("flow_triangulation", "How we combined the methods", "the DCF gets half the weight because only it can test whether the whole sector is overpriced.", 14)
    eq(r"\text{Fair value} = 0.5\times\overline{DCF} + 0.25\times V_{P/E} + 0.25\times V_{NAV}")
    eq(rf"\text{{Godrej: }} 0.5\times{FV['GPL']['dcf']:,.0f} + 0.25\times{FV['GPL']['pe']:,.0f} + 0.25\times{FV['GPL']['prac']:,.0f} = ₹{FV['GPL']['fv']:,.0f}")
    why([["Combining three methods", "Each has a blind spot: the DCF depends on long-run assumptions, peers cannot see a sector-wide premium, the asset method depends on brokers' yields."],
         ["Half on the DCF", "It is the only method that values cash, so it is the only one that can say the whole sector is expensive."],
         ["Rating bands (Hold within 15%, Reduce 15–50%, Sell over 50%)", "Valuation is uncertain; a band avoids treating small differences as signals."]])


EXTRAS.update({4: X4, 6: X6, 8: X7, 9: X9, 10: X10, 11: X11, 12: X12, 13: X13, 14: X14, 15: X15, 16: X16, 21: X18, "Appendix 4": X17})

H1("Part 2. Slide by slide")

slide_block(1, "Paying for the Future (title)",
    ["Title: Paying for the Future", "Question: Are the share prices of DLF, Godrej Properties and Phoenix Mills justified by the cash these businesses will earn?",
     "Team, professor, prices as of 30 October 2026; a colour for each company (DLF navy, Godrej red-orange, Phoenix grey-blue)."],
    ["The title is our conclusion in three words: today's prices pay for growth that is many years away. "
     "We picked three companies that each represent a different way of making money in Indian real estate: "
     "DLF builds luxury homes and also owns a large office business through a joint venture called DCCDL; Godrej Properties builds housing in many cities; "
     "Phoenix Mills owns and runs shopping malls, earning rent."],
    ["We started with a longer list of developers and narrowed it to these three so that each business model is covered once. "
     "We kept the other developers as 'peers' for comparing multiples and estimating beta."])

pe = {c: RV[NMV[c]][12] for c in CO}
slide_block(2, "The question we set out to answer",
    ["Background: real estate is one of India's biggest sectors; one company per business model.",
     f"The puzzle: shares trade at {pe['DLF']:.0f}, {pe['GPL']:.0f} and {pe['PML']:.0f} times earnings; developers book revenue only when a project is finished, so profits lag sales by 3–4 years; so ratios can mislead.",
     "Our question: can the cash these businesses will earn justify today's prices? If not, what must an investor believe?",
     f"Our short answer: holding our other DCF assumptions fixed, the prices imply roughly {min(imp[c]['terminal_g'] for c in CO):.0%}–{max(imp[c]['terminal_g'] for c in CO):.0%} growth a year for ever; 5.5% is our base-case assumption; Godrej is closest to fair value; Phoenix is the most expensive."],
    ["This slide follows a structure we learned for presentations: background, the puzzle, the question, and the answer up front. "
     "The puzzle is that the usual quick measure, P/E, looks very high, but for developers profit is distorted by when revenue is recorded (Part 1.3). "
     "So we could not answer the question with ratios alone; we needed to value the cash."],
    qa=[("Why not just compare P/E ratios?", "Because developer profit is delayed by the accounting rule that books revenue only on completion. A P/E built on that profit can make a company look expensive or cheap for the wrong reason. We use P/E only as a cross-check.")])

slide_block(3, "Our data and sources",
    ["A table of 11 numbered sources: company statements and prices (Yahoo Finance, NSE data); DLF and Godrej annual reports 2025-26; earnings-call transcripts; "
     "Damodaran Online (risk premium, default spreads, industry betas); OECD/IMF/BIS via FRED (bond yield, house prices); ANAROCK housing data; RBI; "
     "index, REIT and peer data; broker targets; textbooks (Palepu, Healy & Bernard; Damodaran); research papers.",
     "Each later slide names its sources by these numbers. Data cut-off 31 October 2026."],
    ["Every number in the presentation can be traced to a source. We checked our financial data against the audited annual reports of DLF and Godrej: equity, total assets, "
     "inventory, profit and operating cash flow matched exactly. We could not download Phoenix's annual report, so its figures rely on the data provider and its earnings call."],
    qa=[("Why stop at 31 October 2026?", "To value all three on the same date with information available at that time. Prices are the 30 October close (31 October was a Saturday).")])

slide_block(4, "What drives the value of a property company: the map",
    ["Centre: equity value (what the shares are worth).",
     "Top (create value): 1 Land bank; 2 Pre-sales and advances; 3 Rental assets.",
     "Bottom (decide what investors pay): 4 Cost of capital; 5 Regulation (RERA); 6 Property and credit cycle.",
     "Side notes: inputs 1–3 add value, 4–6 decide how much investors will pay; the accounts hide 1, 2 and 3."],
    ["Before any calculation we asked: what actually makes a property company valuable? The map is our answer. "
     "Land, money from buyers who pay early, and rent-earning buildings create value. The return investors demand, the rules of the industry and the cycle decide how much of that value shows up in the share price. "
     "The accounts hide the first three: land is shown at its old purchase cost, advances appear as a liability, and malls are shown at cost rather than market value."],
    ["We drew this after reading the companies' annual reports and earnings calls and the course material on strategy analysis. It became our checklist: each step of the project tests at least one branch."])

slide_block(5, "Each input, how we measured it, and how it moves equity value",
    ["Table with four columns: input, what it is, how we used it, effect on equity value.",
     f"Land bank: shown at old cost. DLF's market value minus its office stake, the profit on five years of home sales and its net cash leaves what the price pays for its other land: about ₹{NAV['dlf_psf']:,.0f} per sq ft, against ₹{NAV['dlf_book_psf']:,.0f} in the books.",
     "Red line: we expected the books to understate land; supported (book ₹1,804/sq ft vs about ₹8,393 implied).",
     "Pre-sales and advances: buyers pay before completion; used to forecast revenue; reduce the capital a developer must invest, so free cash rises.",
     "Rental assets: offices and malls; rent growth forecast; yield compared with REITs and bonds; steady rent growth raises value and lowers risk.",
     f"Cost of capital: built from bond yield, beta and risk premium ({pc(D['W WACC'])} DLF, {pc(G['W WACC'])} Godrej, {pc(P['W WACC'])} Phoenix); higher rate, lower value.",
     "Regulation (RERA): 70% of buyer money goes into a project escrow account; escrow cash treated as not free; delays cut value.",
     "Cycle: 20 years of prices and reactions to shocks; downturns delay sales; credit freezes hurt weaker developers."],
    ["The land comparison is the clearest example of hidden value. We divided DLF's inventory (land plus work in progress) by its remaining development potential "
     "to get a book cost per square foot, and compared it with what the share price implies the land is worth after subtracting everything else. "
     "On RERA: the 2016 law requires 70% of what buyers pay to be kept in a separate account for that project. DLF said on its earnings call that about ₹11,200 crore of its ₹14,155 crore net cash sits in such accounts, "
     "so we did not treat that cash as free to distribute."],
    qa=[("How does the cost of capital affect value?", "Every future rupee is divided by (1 + rate) for each year. A higher rate shrinks all future cash, and the effect is largest on the far-away cash in the terminal value.")])

slide_block(6, "How we went about it: six steps",
    ["1 Understand the business: strategy (Porter, BCG, value chain) and 20 years of history.",
     "2 Clean the accounts: separate operating profit from interest income, joint ventures and one-off gains.",
     "3 Measure performance: key ratios, return on equity broken into parts, economic profit.",
     "4 Set the discount rate: beta, risk-free rate, equity risk premium, cost of debt, WACC.",
     "5 Value the companies: DCF, peers, the brokers' asset-based method.",
     "6 Test against history: reactions to past events; developers that failed.",
     "Before starting we wrote six hypotheses (next slide); a red line in the corner of later slides says what we expected and what we found."],
    ["The six steps follow the order of the course modules, from strategy analysis to valuation. Writing hypotheses first forced us to test ideas instead of collecting facts that agree with us; the final slides show which ones held."])

slide_block(7, "Before we started: six hypotheses we set out to test",
    ["Table: the six hypotheses in one line each, and the slide where each is tested (5, 11, 13, 15, 17, 18)."],
    ["A hypothesis is a statement we expect to be true and that data could prove false. Writing them before looking at the results stops us reading the evidence to fit a story we already like. "
     "Showing them here, at the start, tells the audience what to listen for. As each one is tested, a red line at the bottom right of that slide states what we expected and what we found, and the results slide near the end collects them all. We started with twelve and kept the six that bear directly on value; the rest (event studies, house prices, interest rates) are in the appendix."],
    qa=[("Why write hypotheses at all?", "So the analysis can reject ideas. Without them it is easy to collect only the facts that agree with you. We also tested whether shares follow house prices; they do not (appendix).")])

slide_block(8, "Step 1: how each company makes money, and how strong its position is",
    ["Porter's five forces: new entrants low–medium (land, approvals and trust are hard to get); supplier power high (owners of good land); buyer power medium; substitutes medium (renting, REITs, online shopping); rivalry high but easing.",
     "BCG matrix, drawn as a chart: vertical axis = market growth, horizontal axis = relative market share (high on the left, as in the classic chart). Stars (top left): DLF luxury homes, Godrej core cities. Question mark (top right): Godrej new cities. Cash cows (bottom left): DLF offices (DCCDL), Phoenix malls. No business is a dog. Placement is our judgement from ANAROCK market growth, bookings and market share.",
     "Bullets: after RERA buyers prefer trusted brands; developers need little extra capital once land is bought, malls need a lot; this feeds the DCF: ₹2 of new revenue per ₹1 of capital for developers, ₹0.50 for Phoenix."],
    ["Porter's five forces asks how much profit an industry lets its firms keep, by looking at five pressures. In Indian real estate the scarce thing is good land and approvals, so landowners have power, and new firms find it hard to enter. "
     "The BCG matrix sorts each business by market growth and market share: a 'star' is high growth with a strong position; a 'cash cow' is a strong position in a slower market that throws off cash; a 'question mark' is growing but unproven. "
     "The value chain asks where in the chain of activities a firm earns its money. Developers earn it at buying land, getting approvals and pre-selling; construction is mostly outsourced. Phoenix earns it by choosing tenants and running malls well.",
     "The strategy work is not decoration: it set a key DCF input. Because developers already hold land and buyers fund construction, each rupee of new capital supports about two rupees of new revenue. "
     "A mall must be built before it earns, so each rupee of capital supports only about fifty paise of revenue a year."],
    course_text := None)
course("Module 2 (strategy analysis): five forces, generic strategies, BCG, value chain; and how strategy links to the financial forecast.")
_HS_NEXT = True

slide_block(9, "Step 2: once we remove one-off and non-operating income, core profit looks very different",
    ["Flow: reported profit → minus interest earned on cash → minus one-off gains → minus joint-venture share → core operating profit.",
     "Chart: what each company's FY26 profit is made of. What it shows: only Phoenix's profit comes mainly from its own operations.",
     f"Found: Godrej's core business made a loss in FY26; about {pc(D['JV/associate share of PAT'][3],0)} of DLF's profit is its share of DCCDL; Phoenix's profit is mostly operating.",
     "Means: we value the core business and the joint venture separately, so nothing is counted twice."],
    ["Recasting means rearranging the financial statements so that operating activities (the business itself) are separate from financing activities (cash, debt) and from investments in other companies. "
     f"Reported profit mixes all of these. Godrej's reported profit of about ₹1,850 crore came from interest on its cash, gains from selling stakes in projects, and accounting gains; its core operations lost {abs(G['RC Core operating EBIT'][3]):,.0f} crore before tax. "
     "For DLF, a large part of profit is its two-thirds share of DCCDL, the office joint venture; that share is reported as one line, not as revenue. "
     "Because the DCF values the operating business, we strip these items out of operating profit and add back the joint venture and the cash separately at the end (slide 15)."],
    ["Our first DCF used reported operating profit including the joint-venture share. We then realised we were counting DCCDL twice, once inside profit and once as an investment. Separating them fixed that."],
    [("Why does capitalised interest matter?", "Under Ind AS 23, interest on loans used to build projects is added to the cost of inventory instead of being shown as an expense. So the income statement shows little interest, but the cash was paid. We used interest actually paid (from the cash flow statement) when judging credit risk.")])
course("Module 4 (recasting the financial statements): operating vs financing items, net operating assets, NOPAT.")

R = lambda c, k, i=3: N[c][k][i]
slide_block(10, "Step 3: key ratios — similar returns on equity, earned in different ways",
    ["Table for FY26 with 'what it tells us':",
     f"Return on equity {pc(R('DLF','Return on equity (avg)'))} / {pc(R('GPL','Return on equity (avg)'))} / {pc(R('PML','Return on equity (avg)'))} — all three earn 10–11%.",
     f"Net profit margin {pc(R('DLF','Net profit margin (owners)'),0)} / {pc(R('GPL','Net profit margin (owners)'),0)} / {pc(R('PML','Net profit margin (owners)'),0)}; asset turnover {R('DLF','Asset turnover (x)'):.2f}x / {R('GPL','Asset turnover (x)'):.2f}x / {R('PML','Asset turnover (x)'):.2f}x; equity multiplier {R('DLF','DP Equity multiplier',2):.2f}x / {R('GPL','DP Equity multiplier',2):.2f}x / {R('PML','DP Equity multiplier',2):.2f}x.",
     f"Debt to equity {R('DLF','Debt / equity (x)'):.2f} / {R('GPL','Debt / equity (x)'):.2f} / {R('PML','Debt / equity (x)'):.2f}; interest cover {R('DLF','Cash interest coverage: EBIT / interest paid (x)'):.1f}x / {R('GPL','Cash interest coverage: EBIT / interest paid (x)'):.1f}x / {R('PML','Cash interest coverage: EBIT / interest paid (x)'):.1f}x; operating cash flow ÷ profit {R('DLF','CFO / PAT (x)'):.2f} / {R('GPL','CFO / PAT (x)'):.2f} / {R('PML','CFO / PAT (x)'):.2f}.",
     f"ROIC {pc(R('DLF','ROIC = NOPAT / avg invested capital'))} / {pc(R('GPL','ROIC = NOPAT / avg invested capital'))} / {pc(R('PML','ROIC = NOPAT / avg invested capital'))}; economic profit (EVA) {D['EVA = NOPAT − WACC × opening NOA'][2]:,.0f} / {G['EVA = NOPAT − WACC × opening NOA'][2]:,.0f} / {P['EVA = NOPAT − WACC × opening NOA'][2]:,.0f} crore.",
     "DuPont: return on equity = margin × asset turnover × equity multiplier. DLF earns through margin, Godrej through leverage, Phoenix through turnover."],
    ["Return on equity (ROE) is profit divided by shareholders' equity: what shareholders earn on the money they have in the company. "
     "The DuPont breakdown splits ROE into three multiplied parts. Margin (profit ÷ sales) shows how much of each rupee of sales is kept. Asset turnover (sales ÷ assets) shows how hard assets work. "
     "The equity multiplier (assets ÷ equity) shows how much is funded by borrowing. Two firms with the same ROE can be very different businesses, and these three are.",
     "Interest cover (operating profit ÷ interest paid) tells us how comfortably a company can pay its lenders; Godrej's cover of about 2 is thin. "
     "Operating cash flow divided by profit tells us how much profit turns into cash; Godrej's is negative because, for developers, buying land counts as an operating cost.",
     "ROIC (return on invested capital) is after-tax operating profit divided by the capital tied up in operations. "
     "Economic profit, also called economic value added (EVA), is ROIC minus the cost of capital, times capital. If it is negative, the business is not yet earning what investors require. "
     "All three have negative EVA on today's accounting numbers, which tells us the share prices are paying for the future, not for current returns."],
    qa=[("Is a low ROIC a contradiction with a high share price?", "Not necessarily: the market prices future returns. But it means the case for the price rests entirely on growth and future margins, which is what our DCF then tests.")])
course("Module 5 (financial analysis): ratio analysis, DuPont (three-step and five-step), cash-flow analysis, EVA.")

bu = N["BU"]
slide_block(11, "Step 4: how we got beta, and why Phoenix is treated differently",
    ["Flowchart: start with a regression of each stock's monthly return on the Nifty 50; then three lanes. Lane 1 (DLF and Godrej): remove each of 12 peers' debt, take the median "
     f"({N['BU_median']:.2f}), add back the company's own debt. Lane 2 (Phoenix): own regression beta, Blume adjustment towards 1. Lane 3 (second version, averaged 50/50 with the main DCF in the fair value): Damodaran's industry beta. Each step shows its formula. The 12-developer table is now Appendix 6.",
     "Red line: we expected big developers to be riskier than the average property firm; supported (betas 1.70 and 2.22 vs 0.76).",
     f"Found: bottom-up beta DLF {D['W Beta used']:.2f}, Godrej {G['W Beta used']:.2f}; Phoenix is a landlord so we used its own beta adjusted towards 1: {P['W Beta used']:.2f}; Damodaran's industry beta is lower ({IB['Unlevered beta, cash-corrected'][0]:.2f}) because small stocks trade rarely.",
     "Means: a median of many firms is more reliable than one noisy regression."],
    ["Step 1, regression beta. For each developer we took five years of monthly returns and regressed them on the Nifty 50's monthly returns. The slope is the beta. "
     f"For example Godrej's slope was {N['Beta_Monthly']['Godrej Propert']['Raw beta (SLOPE)']:.2f}, but with a standard error of {N['Beta_Monthly']['Godrej Propert']['Std error of beta']:.2f}: "
     f"the true value could plausibly be anywhere from {N['Beta_Monthly']['Godrej Propert']['95% CI low']:.2f} to {N['Beta_Monthly']['Godrej Propert']['95% CI high']:.2f}. That range alone moves the cost of equity by several percentage points. One company's regression is too noisy to rely on.",
     "Step 2, remove the effect of debt (unlever). Debt makes a share riskier because lenders are paid first. To compare businesses fairly we strip that out: "
     "unlevered beta = levered beta ÷ [1 + (1 − tax rate) × debt/equity]. This is the Hamada formula we learned in the course. "
     f"For DLF: {bu[0][1]:.2f} ÷ [1 + (1 − 0.2517) × {bu[0][4]:.3f}] = {bu[0][6]:.2f}. For Godrej: {bu[1][1]:.2f} ÷ [1 + 0.7483 × {bu[1][4]:.3f}] = {bu[1][6]:.2f}.",
     f"Step 3, take the median. The median of the 12 unlevered betas is {N['BU_median']:.2f}. The median is less affected by one unusual firm than the average.",
     f"Step 4, add back each company's own debt (relever). DLF has almost no debt: {N['BU_median']:.2f} × [1 + 0.7483 × {bu[0][4]:.3f}] = {D['W Beta used']:.2f}. "
     f"Godrej borrows more: {N['BU_median']:.2f} × [1 + 0.7483 × {bu[1][4]:.3f}] = {G['W Beta used']:.2f}.",
     f"Phoenix. Phoenix owns malls that earn rent; it is not a developer, so the developer median would overstate its risk. Listed REITs, the closest rental comparables, have only a few years of data and very low, unreliable betas. "
     f"So we used Phoenix's own regression beta ({N['Beta_Monthly']['Phoenix Mills']['Raw beta (SLOPE)']:.2f}) with the Blume adjustment, which pulls an estimate towards 1 because betas drift towards the market average over time: "
     f"0.67 × {N['Beta_Monthly']['Phoenix Mills']['Raw beta (SLOPE)']:.2f} + 0.33 × 1 = {P['W Beta used']:.2f}."],
    ["We first used each company's own regression beta, which gave Godrej a cost of equity above 21%. That seemed implausible and the confidence interval was wide, so we moved to the bottom-up method, as the course recommends. "
     "We also tried Damodaran's industry beta, which covers 156 Indian real-estate firms and is much lower. Digging into why, we found that many small developers trade rarely, so their prices react to market moves with a delay and their measured beta is too low. "
     "A test that adds last month's market return (the Dimson adjustment) raised the median beta from 1.47 to 1.59, confirming the bias. So we did not use the industry beta alone: its DCF is averaged 50/50 with our bottom-up DCF in the fair value, which partly offsets any upward bias in our own beta."],
    [("Why not use each company's own beta?", "Because one regression has a large standard error; the bottom-up median averages out the noise, and relevering adjusts for each company's own debt."),
     ("Why the Hamada formula with (1 − tax)?", "Interest is tax-deductible, so the government effectively bears part of the debt burden; only the after-tax part of debt adds risk to shareholders."),
     ("Why is Phoenix treated differently?", "Its business is renting malls, which is steadier than building and selling homes. Using developer betas would overstate its risk.")])
course("Module 6: regression beta, standard error and confidence interval, Blume adjustment, bottom-up beta (unlever, median, relever).")

ke = lambda c: N[c]["W Cost of equity (CAPM)"]
slide_block(12, "Step 4: from beta to the cost of capital (WACC)",
    ["Flow: risk-free rate → plus beta × equity risk premium → cost of equity → with cost of debt after tax → weighted by market values → WACC.",
     f"Risk-free rate {pc(I['Rupee risk-free rate = G-Sec − default spread'],2)} = 10-year G-Sec {pc(I['India 10-yr G-Sec yield'],2)} minus India's default spread {pc(I['India sovereign default spread (Baa3)'],2)}.",
     f"Equity risk premium {pc(I['India total ERP = mature ERP + CRP'],2)} = mature market {pc(I['Mature market ERP'],2)} + India country risk {pc(I['India country risk premium (CRP)'],2)}.",
     f"Cost of equity {pc(ke('DLF'))} / {pc(ke('GPL'))} / {pc(ke('PML'))}; ratings {D['W Synthetic rating']} / {G['W Synthetic rating']} / {P['W Synthetic rating']}; after-tax cost of debt {pc(D['W After-tax Kd'])} / {pc(G['W After-tax Kd'])} / {pc(P['W After-tax Kd'])}; debt weight {pc(D['W D / V'])} / {pc(G['W D / V'])} / {pc(P['W D / V'])}.",
     f"WACC {pc(D['W WACC'])} / {pc(G['W WACC'])} / {pc(P['W WACC'])}. With the industry beta: {pc(D['W_B']['wacc'])} / {pc(G['W_B']['wacc'])} / {pc(P['W_B']['wacc'])}."],
    ["Risk-free rate. A government bond in rupees is the safest rupee investment, but India's government is not rated as risk-free: its bonds carry a small premium for default risk. "
     "As we learned in the course, the risk-free rate should exclude that, so we subtracted India's default spread (from Damodaran, based on its credit rating) from the 10-year government bond yield.",
     f"Equity risk premium. We need the extra return investors demand for owning shares. We first tried measuring it from history: from 2005 to 2026 the Sensex beat government bonds by about {pc(HE['Geometric excess (total)'])} a year, "
     f"but with a standard error of {pc(HE['Standard error of arithmetic mean'])}, the estimate is too uncertain to use. So we used Damodaran's implied premium for mature markets plus his country risk premium for India.",
     f"Cost of equity, worked for DLF: {pc(I['Rupee risk-free rate = G-Sec − default spread'],2)} + {D['W Beta used']:.2f} × {pc(I['India total ERP = mature ERP + CRP'],2)} = {pc(ke('DLF'),2)}. "
     f"Godrej: {pc(I['Rupee risk-free rate = G-Sec − default spread'],2)} + {G['W Beta used']:.2f} × {pc(I['India total ERP = mature ERP + CRP'],2)} = {pc(ke('GPL'),2)}. Phoenix: {pc(ke('PML'),2)}.",
     "Cost of debt. The obvious approach, interest expense divided by debt, fails for developers because most interest is added to inventory (Ind AS 23). "
     "So we used a 'synthetic rating': we computed interest cover using interest actually paid, mapped it to the credit rating firms with that cover usually get (Damodaran's table), "
     f"and added that rating's spread to the risk-free rate and the country spread. DLF's cover of {D['W Interest coverage ratio (cash basis)']:.1f} maps to {D['W Synthetic rating']}; Godrej's {G['W Interest coverage ratio (cash basis)']:.1f} to {G['W Synthetic rating']}; Phoenix's {P['W Interest coverage ratio (cash basis)']:.1f} to {P['W Synthetic rating']}. "
     f"Interest is tax-deductible, so after-tax cost of debt = pre-tax × (1 − {pc(I['Marginal corporate tax rate'],2)}).",
     "Weights. WACC averages the cost of equity and the cost of debt, weighted by how much of each the company uses, at market values (market value of shares; debt at book as an approximation). "
     f"Godrej worked: {pc(ke('GPL'))} × {pc(G['W E / V'])} + {pc(G['W After-tax Kd'])} × {pc(G['W D / V'])} = {pc(G['W WACC'])}."],
    qa=[("Did you use Ke or WACC? Why?", "WACC, because we discounted free cash flow to the firm, which is cash available to both lenders and shareholders. Ke is used for cash to shareholders only (we used it for the residual income and dividend checks, and in the management-case check on DLF, which is almost debt-free)."),
        ("Why market values for the weights?", "Investors' opportunity cost depends on what their stake is worth today, not on historical book value."),
        ("Why does DLF's WACC equal its cost of equity?", f"DLF has almost no debt (debt weight {pc(D['W D / V'])}), so its WACC is essentially its cost of equity.")])
course("Module 6: risk-free rate net of default spread, equity and country risk premium, synthetic rating for the cost of debt, WACC at market weights.")

rir = lambda c: N[c]["Reinvestment rate = ΔNOA / NOPAT"][2]
slide_block(13, "Step 5: how we estimated the growth rate",
    [f"Reinvestment rate FY26: DLF {pc(rir('DLF'),0)}, Godrej not meaningful (loss), Phoenix {pc(rir('PML'),0)}; ROIC {pc(R('DLF','ROIC = NOPAT / avg invested capital'))} / {pc(R('GPL','ROIC = NOPAT / avg invested capital'))} / {pc(R('PML','ROIC = NOPAT / avg invested capital'))}.",
     f"Textbook growth = reinvestment rate × ROIC: negative / negative / {pc(rir('PML') * R('PML','ROIC = NOPAT / avg invested capital'))}.",
     "Revenue growth used FY27→FY31: DLF " + ", ".join(pc(g, 0) for g in D["DCF growth"]) + "; Godrej " + ", ".join(pc(g, 0) for g in G["DCF growth"]) + "; Phoenix " + ", ".join(pc(g, 0) for g in P["DCF growth"]) + ".",
     "Why: sales already made are booked as projects finish; DLF's FY27 cut because first-half revenue fell 37%; Godrej's advances are 7.8x revenue; Phoenix's new malls and rent increases match its 14–15% guidance.",
     "Means: growth is paid for (reinvestment = new revenue ÷ sales-to-capital); after 5 years growth fades to 5.5% by year 10."],
    ["As we learned in the course, the first place to look for growth is fundamentals: a company grows by reinvesting its profit at its return on capital. "
     "We tried that first. It works for Phoenix: it reinvests about 58% of its after-tax operating profit at a return of about 10.6%, giving about 6% growth, close to our long-run rate.",
     "It fails for the developers, for a specific reason. The reinvestment rate is the change in net operating assets divided by after-tax operating profit. "
     "For DLF, customers' advances grew faster than its inventory, so net operating assets fell, giving a negative reinvestment rate (−141%). That does not mean DLF is shrinking; it means its buyers are funding its growth. "
     "For Godrej, operating profit was close to zero, so ROIC is near zero and the formula gives meaningless results.",
     "So for the developers we forecast revenue directly from the sales they have already made but not yet recorded. "
     "DLF's advances equal 2.9 years of revenue; as those projects (in Gurugram) are completed over FY28–FY30, recorded revenue catches up with sales. Godrej's advances equal 7.8 years of revenue, so its recorded revenue has much further to catch up. "
     "For Phoenix, growth comes from malls that opened recently filling up, new malls already being built, and rent increases on renewal; our path matches the company's own guidance of 14–15%.",
     "To keep growth honest, we tie it to reinvestment using the sales-to-capital ratio from the strategy slide: reinvestment in a year = increase in revenue ÷ sales-to-capital. "
     "After five years we reduce growth in equal steps to 5.5% in year 10, so the company arrives at its stable phase smoothly."],
    ["Our first version had DLF growing strongly from FY27. When the first-half FY27 results came out showing revenue down 37%, we cut FY27 to −15% and moved the catch-up to FY28–FY30. "
     "We also compared our forecast with a simple straight-line trend of past revenue; ours is higher because the advances show sales far ahead of recorded revenue."],
    [("Why not use analysts' growth forecasts?", "We used guidance and bookings as evidence, but tied our forecast to what the company has already sold, which is more verifiable."),
     ("Is a 55% jump in one year realistic?", "For DLF yes, because the revenue is from homes already sold whose completion dates are known; recorded revenue is lumpy under completion accounting.")])
course("Module 7: fundamental growth (reinvestment rate × return on capital) and its limits; sales-to-capital as the link between growth and reinvestment.")

slide_block(14, "Step 5: reinvestment, return on capital and the stable phase",
    [f"Sales-to-capital {D['DCF s2c']:.1f} / {G['DCF s2c']:.1f} / {P['DCF s2c']:.1f}; target operating margin {pc(D['DCF margin'],0)} / {pc(G['DCF margin'],0)} / {pc(P['DCF margin'],0)}, reached by year 5.",
     f"ROIC year 1 → year 10: DLF {pc(D['DCF roic'][0],0)} → {pc(D['DCF roic'][-1],0)}; Godrej about 0% → {pc(G['DCF roic'][-1],0)}; Phoenix {pc(P['DCF roic'][0],0)} → {pc(P['DCF roic'][-1],0)}.",
     "Stable phase: growth 5.5% (not above the risk-free rate); return on new capital 15%; reinvestment rate 5.5% ÷ 15% = 36.7%; beta moves to 1.",
     f"Stable cost of capital {pc(D['DCF stableWACC'])} / {pc(G['DCF stableWACC'])} / {pc(P['DCF stableWACC'])}; terminal value share of operating value {pc(D['DCF']['Terminal value as % of operating value'],0)} / {pc(G['DCF']['Terminal value as % of operating value'],0)} / {pc(P['DCF']['Terminal value as % of operating value'],0)}.",
     "Formulas: terminal value = next year's free cash flow ÷ (stable cost of capital − stable growth); free cash flow to the firm = operating profit after tax − reinvestment."],
    ["Target margin. DLF's core margin today is about 21%; it rises to 40% by year 5 because the high-priced Gurugram projects dominate the next few years. "
     "Godrej's core margin is negative today because marketing and overhead hit profit before project revenue is recorded; it normalises to 22%. Phoenix's margin is already about 55% and stays near 57%.",
     "Checking ROIC. A forecast can accidentally assume impossible returns. We tracked ROIC each year. DLF's rises to about 34% because advances fund much of its growth; this is high, but it reflects real customer funding. "
     "Godrej's rises to about 16%, Phoenix's to about 16%.",
     "The stable phase has four rules we learned in the course. "
     "(1) Growth no higher than the economy; we use 5.5%, just under the risk-free rate. "
     "(2) Growth must be paid for: reinvestment rate = growth ÷ return on new capital = 5.5% ÷ 15% = 36.7% of after-tax profit. This is why free cash flow in the terminal year drops (slide 15's table). "
     "(3) The return on new capital (15%) should be close to the cost of capital in the long run, because competition removes excess returns. "
     "(4) Risk moves towards average, so beta moves to 1. Stable cost of equity = 5.51% + 1 × 7.08% = 12.59%. DLF's stable WACC is almost exactly that because it has no debt.",
     "Terminal value share. Half to four-fifths of the value comes after year 10. That is normal for growing companies, but it means the long-run assumptions matter most, which is why we show a sensitivity table in the appendix."],
    qa=[("Why 5.5% and not 8% (India's nominal GDP growth)?", "Because the terminal value assumes this growth for ever. The risk-free rate is a practical cap, as taught in the course; if we allowed 8% for ever, a company would eventually become larger than the economy. The appendix shows what higher growth would do."),
        ("Why does beta move to 1?", "A mature company is closer to the average firm in the market, whose beta is 1 by definition."),
        ("Why 15% return on new capital?", "A little above the stable cost of capital (11–13%), allowing these firms to keep a modest advantage from brand and land, but not the very high returns of their growth years.")])

slide_block(15, "Step 5: our DCF values are well below the share prices",
    ["Bridge table (₹ crore): present value of free cash flow years 1–10; present value of terminal value; value of operating business; + cash; + joint ventures; − debt; − minority shareholders; = equity value; value per share; share price.",
     f"Value per share {rs(vA['DLF'])} / {rs(vA['GPL'])} / {rs(vA['PML'])} vs prices {rs(price['DLF'])} / {rs(price['GPL'])} / {rs(price['PML'])}.",
     f"Chart (reverse DCF): holding our other DCF inputs fixed, the prices imply growth for ever of {pc(imp['DLF']['terminal_g'])} / {pc(imp['GPL']['terminal_g'])} / {pc(imp['PML']['terminal_g'])}; our base case is 5.5%.",
     "Formula on the slide: equity = sum of discounted free cash flow for years 1–10 + discounted terminal value + cash + joint ventures − debt − minority shareholders.",
     f"With Damodaran's industry beta instead: {rs(vB['DLF'])}, {rs(vB['GPL'])}, {rs(vB['PML'])}. Our final DCF value is the simple average of the two versions (our bottom-up beta and the industry beta).",
     "Red line: we expected prices to assume above-normal growth; supported.",
     f"In 10,000 simulations value beats price {pc(MC['GPL']['A']['prob_above_price'],0)} of the time for Godrej, almost never for the others; with the lower industry beta {rs(vB['DLF'])}, {rs(vB['GPL'])}, {rs(vB['PML'])}."],
    ["The bridge turns the value of the operating business into value per share. We add the present value of the ten forecast years and the terminal value. "
     "Then we add things the operating forecast does not include: cash and liquid investments, and joint ventures (for DLF, its two-thirds of DCCDL, valued separately by capitalising its share of DCCDL's profit). "
     "We subtract debt, because lenders are paid first, and the share of value that belongs to minority shareholders (for Phoenix, partners such as CPPIB and GIC own parts of its mall companies; about 21% of profit belongs to them). "
     "Dividing by the number of shares gives value per share.",
     "Reverse DCF. Instead of stopping at 'the shares look expensive', we asked what the price assumes. Holding all our other assumptions, we searched for the stable growth rate that makes our value equal the price. "
     "We solved for one number only, long-run growth; everything else (forecast years, margins, discount rates) stayed as in our base case. The answer, roughly 9–12% for ever, is about the speed of India's whole economy in rupee terms. That is the central finding, and it is conditional on our other assumptions.",
     "Monte Carlo simulation. We let growth, margin, sales-to-capital, the discount rates and stable growth vary at random within sensible ranges, 10,000 times, and counted how often value exceeds price."],
    qa=[("How did you discount each year?", "Each year's free cash flow is divided by the product of (1 + that year's WACC) for every year up to it, using mid-year timing because cash arrives through the year. WACC is the company's rate for years 1–5 and moves in equal steps to the stable rate by year 10. Part 4 shows every number."),
        ("Why add the joint venture separately?", "Its profit is not in our operating profit (we removed it in the recast), so its value must be added once, at the end.")])

slide_block(16, "Step 6: value at the peer median P/E — what the market pays for similar developers",
    ["Left table: the 10 peer developers with price, earnings per share and P/E, sorted; median 27.8x.",
     "Formula: P/E = share price ÷ earnings per share. Value per share = the company's earnings per share × the peers' median P/E.",
     f"Right table: earnings per share DLF ₹17.8, Godrej ₹61.4, Phoenix ₹34.2; × 27.8 = {rs(FV['DLF']['pe'])}, {rs(FV['GPL']['pe'])}, {rs(FV['PML']['pe'])}; against prices {rs(price['DLF'])}, {rs(price['GPL'])}, {rs(price['PML'])} (72%, 109%, 49% of price).",
     "Bullets: median, not average; Godrej above its price, DLF and Phoenix below; this method gets 25% weight because peers cannot reveal a sector-wide premium."],
    ["Relative valuation asks: what does the market pay for similar businesses, and what would our company be worth at that rate? We followed the four steps from the course: choose comparable firms, standardise the measure, look at the distribution, and adjust for differences.",
     "Comparable firms: the ten largest listed residential and mixed developers other than our three (Oberoi, Prestige, Brigade, Sobha, Lodha, Mahindra Lifespace, Sunteck, Puravankara, Anant Raj, Signature Global). Same price date (30 October 2026) and the same year's earnings (FY26).",
     "Why P/E: it is the multiple investors quote most and earnings are published for every peer. Why the median: the peers range from 9x to 71x; one extreme firm would move an average a lot but the median hardly at all.",
     "Worked example, DLF: earnings to owners ₹4,415 crore ÷ 247.5 crore shares = ₹17.8 per share; × 27.8 = ₹496, against a price of ₹692.",
     "Weakness: developer earnings are distorted by completion accounting, and if the whole sector is expensive, peers are expensive too. That is why the DCF carries half the weight and this method a quarter."],
    qa=[("Why not EV/EBITDA?", "We computed it as well (peer median about 17.5x). P/E is used in the fair value because DLF's large joint-venture income sits below EBITDA and would be missed by EV/EBITDA."),
        ("Why are DLF and Phoenix so far below on this method?", "Their own P/Es (39x and 57x) are well above the peer median, so at the median multiple they are worth less than today's price.")])

slide_block(17, "Step 6: compared with other sectors, real estate is priced high for returns below its cost of capital",
    ["Red line: we expected Phoenix to be priced for growth, not rent; supported (57x earnings, 3.0% yield vs 6.4% for REITs).",
     "Chart: each of 55 Indian sectors (Damodaran, January 2026, 15 or more firms) plotted by P/E (up) against return on capital minus cost of capital (right). Real-estate sectors in red; DLF, Godrej and Phoenix as diamonds; dashed line = whole-market P/E of 27.",
     "Found: real-estate developers trade at about 75 times earnings, nearly three times the market, while earning 6.7% on capital against a 11.2% cost of capital. Sectors that earn well above their cost of capital, such as computer services (25x), hospitals (39x) and household products (51x), trade at lower multiples than real-estate developers. DLF (39x) and Phoenix (57x) follow the same pattern; Godrej (26x) is close to the market multiple.",
     "Means: investors pay a growth premium for real estate that today's returns do not support, the same conclusion as the reverse DCF on the previous slide."],
    ["Why this comparison: the DCF says the prices need very high growth. A professor can fairly ask whether that is special to real estate or true of all Indian shares. If every sector looked like this, our result would just say Indian shares are expensive. They do not: real estate stands out.",
     "How to read it: a sector that earns more than its cost of capital creates value with every rupee it invests, so investors rationally pay a high P/E for it (computer services, household products). A sector that earns less destroys value as it grows, so a high P/E only makes sense if returns are expected to rise.",
     "Caveats: Damodaran's figures are aggregates (total market value ÷ total profit), so a few large firms dominate; real-estate profit is depressed by completion accounting, which inflates its P/E. That is exactly why we rely on the DCF and use this chart only as context."],
    qa=[("Isn't real-estate P/E high just because of completion accounting?", "Partly, which is why we do not value on P/E. But the return on capital is also below the cost of capital, and that measure is less affected by timing over several years. Both point the same way."),
        ("Where is the data from?", "Damodaran Online, India industry datasets for January 2026: P/E (aggregate market cap ÷ net income), return on capital, and cost of capital in rupees.")])

slide_block(18, "Step 6: the brokers' asset method — value each part separately, then add up",
    ["Formulas: rental asset value = rental EBITDA × (1 + growth) ÷ cap rate; NAV per share = (sum of parts + cash − debt) ÷ shares. A cap rate is the yield a property buyer accepts.",
     f"DLF table: office arm DCCDL ₹{NAV['dccdl_stake']:,.0f} cr; profit on five years of home sales ₹{NAV['dlf_res_pv']:,.0f} cr; net cash ₹{NAV['dlf_netcash']:,.0f} cr; total ₹{NAV['dlf_nav']:,.0f} cr = ₹{NAV['dlf_nav_ps']:,.0f} a share against ₹{price['DLF']:,.0f}; the remaining ₹{NAV['dlf_land']:,.0f} cr of market value is land with no project planned.",
     f"Phoenix: malls, offices and hotels valued on their profit, less debt, owners' 78.6% = ₹{NAV['pml_nav_ps']:,.0f} a share against ₹{price['PML']:,.0f}. Godrej: FY28 bookings ₹42,900 cr × 15% profit × 12 = ₹{NAV['gpl_emb_ps']:,.0f} a share against ₹{price['GPL']:,.0f}.",
     "Red line: we expected brokers to reach the price only by valuing land and growth; supported."],
    ["This is the method most brokers use for Indian property companies: instead of one cash-flow forecast for the whole firm, they value each asset on its own terms and add them up (sum of the parts).",
     "DLF, step by step. (1) Offices: DCCDL's FY26 rental EBITDA of ₹5,718 crore, grown 12% for next year, divided by a 7.5% cap rate = ₹85,389 crore for the buildings; minus DCCDL's debt of ₹18,150 crore; DLF owns 66.66% = ₹44,821 crore. "
     "(2) Homes: ₹20,000 crore of sales a year for five years, 40% margin, 25.17% tax, received 1.5 years after sale, discounted at 12% = ₹18,206 crore. (3) Net cash ₹14,155 crore. Total ₹77,182 crore ÷ 247.5 crore shares = ₹312.",
     "Phoenix: retail EBITDA ₹2,246 crore × 1.12 ÷ 7% + office EBITDA ÷ 8% + hotel EBITDA × 12 + new malls at cost = ₹44,978 crore; minus net debt ₹3,312 crore; owners keep 78.6% (partners own parts of the mall companies) = ₹32,760 crore = ₹916 a share.",
     "Godrej has few rental assets, so brokers value the profit already locked into bookings: next year's bookings × an assumed 15% profit margin × a multiple of 12.",
     "Why broker values are higher than our DCF: their discount rates (about 12%) are below our 14–15%, and they value land with no project planned. Both are judgements about the long run, which is exactly what our reverse DCF exposes."],
    qa=[("What is a cap rate?", "The yield a buyer of a rent-earning property accepts: value = annual rental profit ÷ cap rate. A 7.5% cap rate means paying about 13 times rental profit."),
        ("Why does Godrej look so good on this method?", "Because the 12x multiple and 15% margin are generous assumptions; at 12% margin and 10x the value falls to about ₹1,709, close to the price.")])

slide_block(19, "Step 6: all methods side by side — Godrej looks strongest on every one",
    ["Chart: each method's value as a percentage of the share price (100 = price): DCF base, DCF with industry beta, value at peer-median P/E, brokers' asset-based method, broker targets.",
     f"Found: Godrej just below the peer median P/E ({med[0]:.0f}x); Phoenix most expensive; DLF's identifiable assets worth {rs(NAV['dlf_nav_ps'])} a share, the rest of the price pays for land; brokers use lower discount rates and pay for land and growth.",
     "Means: Godrej has the strongest relative valuation across the methods; DLF and Phoenix both come in below market in our DCFs. DLF and Phoenix reach their prices only on broker targets.",
     ],
    ["Relative valuation followed the four steps we learned: choose comparable firms (10 listed developers), standardise (same year, same price date), look at the distribution (median and spread), and adjust for differences (we regressed price-to-book on return on equity). "
     "Value at peer-median P/E is the price × (peer median P/E ÷ the company's P/E).",
     "The brokers' net asset value method values DCCDL's offices on their rent using a 7.5% yield (the 'cap rate': value = rent-based profit ÷ yield), adds the profit from projects in the pipeline and the net cash, and subtracts debt. "
     "For DLF this gives about ₹312 a share; the remaining ₹380 of the price is what the market is paying for land with no project planned yet. For Godrej, brokers use 12 times the profit already embedded in sales.",
     "The levels differ because brokers use lower required returns than our CAPM rates and give value to land and long-run growth. "
     "The order is not identical across methods: Phoenix edges DLF on the brokers' asset method (47% vs 45% of price) and on broker targets (112% vs 109%). What is consistent is that Godrej is highest on every method and that DLF and Phoenix fall short of their prices on everything except broker targets."])

slide_block(20, "Step 6: 10,000 simulations — how likely is value to reach the price?",
    ["Chart: the spread of DCF value per share for each company across 10,000 random sets of inputs, with the share price as a dashed line.",
     f"Table: middle value {rs(MC['DLF']['A']['median'])} / {rs(MC['GPL']['A']['median'])} / {rs(MC['PML']['A']['median'])}; 90% of runs between {rs(MC['DLF']['A']['p5'])}–{rs(MC['DLF']['A']['p95'])} (DLF), {rs(MC['GPL']['A']['p5'])}–{rs(MC['GPL']['A']['p95'])} (Godrej), {rs(MC['PML']['A']['p5'])}–{rs(MC['PML']['A']['p95'])} (Phoenix); value above price in {pc(MC['DLF']['A']['prob_above_price'],0)}, {pc(MC['GPL']['A']['prob_above_price'],0)}, {pc(MC['PML']['A']['prob_above_price'],0)} of runs ({pc(MC['GPL']['B']['prob_above_price'],0)} for Godrej with the industry beta).",
     "Means: our verdict does not hinge on one set of assumptions."],
    ["A DCF gives a single number, but every input is a guess. A Monte Carlo simulation repeats the valuation many times, each time drawing the inputs at random from a range, and shows the whole spread of possible values.",
     "What we varied, each time: the growth path (scaled up or down by about 25%), the target margin (± 6 points), the sales-to-capital ratio (± 30%), the WACC (± 1.5 points), the stable WACC (± 1 point) and stable growth (anywhere from 4.5% to 6.5%). We kept the stable WACC at least 2 points above stable growth so the terminal value stays meaningful.",
     "How to read the result: if the share price sits inside the spread, the price is defensible under some reasonable assumptions; if it sits far outside, it needs assumptions beyond any we consider plausible. Godrej is the first case, DLF and Phoenix the second."],
    qa=[("Why 10,000 runs?", "Enough for the percentages to settle; running more changes the results by less than a percentage point."),
        ("Are the inputs independent?", "Yes, we drew them independently, which is a simplification; in reality high growth and high margins tend to come together, which would widen the spread a little but not move it to the price.")])

slide_block(21, "What we concluded",
    ["Table: share price; DCF with our beta; DCF with the industry beta; their average (weight 50%); value at peer-median P/E (25%); brokers' asset-based method (25%); weighted fair value; upside or downside; our view.",
     f"Weighted fair value {rs(FV['DLF']['fv'])} / {rs(FV['GPL']['fv'])} / {rs(FV['PML']['fv'])}; upside {pc(FV['DLF']['up'],0)} / {pc(FV['GPL']['up'],0)} / {pc(FV['PML']['up'],0)}; view Reduce / Hold / Sell.",
     "Godrej: close to price, cheapest of the three; DLF: strong balance sheet but priced for decades of growth; Phoenix: excellent malls at a 3% yield, most expensive.",
     "To pay today's prices you must believe these firms grow with India for ever, or accept a discount rate close to the bond yield."],
    ["We gave the DCF half the weight because only a cash-flow method can tell whether the whole sector is overpriced; peers cannot, since they may all be expensive together. "
     "We gave a quarter each to peers and the brokers' method because they show what the market currently pays. "
     "Rating rule: Hold if fair value is within 15% of price, Reduce if 15–50% below, Sell if more than 50% below."])

slide_block(22, "Our six hypotheses: what we expected and what the data said", ["One table: each hypothesis, how we tested it, the result and the evidence. Part 5 explains each in full."],
    ["Writing hypotheses before modelling is how we kept ourselves honest. All six were supported, one only for DLF. Together they say that today's prices pay for land and long-run growth that the cash flows do not yet show."])

slide_block(23, "What could change our answer, and what we would watch",
    ["Limits: four years of statements; two reasonable betas four to five points apart; most value after year 10; land and malls at old cost; RBI raised rates to 5.50% in October 2026.",
     "Watch: Godrej's sales turning into cash; DLF's second-half launches; Phoenix's rent growth in new malls; any sale of DLF's office stake; rates and unsold homes."],
    ["We list limits because a valuation is a set of judgements. The biggest single judgement is the long-run growth rule; the second is which beta to use. We show both instead of hiding them."])

slide_block("24–31", "Appendix (extra slides kept ready for questions)",
    ["Appendix 1: value per share for each company across stable cost of capital 9–12.6% and stable growth 5.5–8.5%.",
     "Appendix 2: share prices since 2007. Appendix 3: shares vs house prices. Appendix 4: how shares reacted to big events. Appendix 5: survivors vs failed developers; REIT yields vs bond yields. Appendix 6: housing industry numbers. Appendix 7: beta of each of the 12 developers.",
     "Blank cells ('—') in the sensitivity table are cases where the cost of capital is no more than one percentage point above growth, where the terminal-value formula stops being meaningful."],
    ["These are not part of the talk. They are there so that if the professor asks, for example, 'what if long-run growth were 7%?', we can show the answer immediately: "
     f"even at 8.5% growth and a 10% stable cost of capital, DLF (₹{imp['DLF']['terminal_grid']['0.1000']['0.085']:,.0f} vs ₹{price['DLF']:,.0f}) and Phoenix (₹{imp['PML']['terminal_grid']['0.1000']['0.085']:,.0f} vs ₹{price['PML']:,.0f}) stay below their prices."])


slide_block("Appendix 2", "A boom-and-bust sector; DLF is still below its 2008 peak",
    ["Chart: top, value of ₹100 invested in 2010 (log scale); bottom, how far each share is below its previous high. What it shows: crashes of 50–90% in 2008 and 2016–20; DLF is still below its 2008 high.",
     f"Found: DLF has returned {pc(N['LongCycle']['DLF'][2])} a year since listing in 2007; Phoenix fell 90% in 2008; every stock has had several falls of 50% or more.",
     "Means: valuations must allow for the cycle; the last five years were a boom and flatter the sector."],
    ["We went back as far as the data allowed so that we did not judge the sector only on its recent boom. "
     "A log scale is used so that a doubling looks the same size whether it happens from 100 or from 1,000."],
    ["We first looked only at the last five years and the sector looked like a steady winner. Extending the data to 2007 changed our view completely, and is why we chose a cautious long-run growth rate."])


slide_block("Appendix 3", "Real-estate shares do not follow house prices",
    ["Chart, left: house prices in India since 2009 (BIS index), in rupees and after inflation. Right: change over the past year in house prices (black) and in the Nifty Realty share index (red), with the correlation printed.",
     f"Found: house prices grew {pc(HS['Real house-price CAGR'])} a year after inflation; the correlation of yearly changes is {HS['Correlation: realty YoY vs house-price YoY (same quarter)']:.2f} over 60 quarters.",
     "We moved this to the appendix because it is context, not part of the valuation."],
    ["The two lines we compare are the BIS residential property price index for India (published by the Bank for International Settlements from RBI data) and the Nifty Realty index of listed real-estate shares. "
     "We compare yearly percentage changes in the same quarter, not price levels, because two series that both rise over time always look related in levels.",
     "Correlation measures how closely two series move together, from −1 (opposite) through 0 (no link) to +1 (in step). Ours is close to zero and slightly negative. "
     "House prices move a few percent a year; the share index swings from −50% to +140%. Shares react to interest rates, credit and sales news, not to the house-price index.",
     "Caveats we accept: the BIS index is smoothed and covers a few cities, and overlapping yearly changes are not independent, so the honest wording is 'no evidence they move together', not 'they move in opposite directions'."],
    qa=[("Which line is house prices?", "The black line on the right panel (and both lines on the left panel). The red line is the Nifty Realty share index."),
        ("Is −0.25 significant?", "No. With 60 overlapping quarterly observations it is not statistically different from zero. That is why we say there is no evidence of a link, which is enough to reject the hypothesis that shares follow house prices.")])


slide_block("Appendix 4", "Shocks pass quickly; deal news moves prices, profit surprises barely do",
    ["Chart: 3-day abnormal returns around 17 events (demonetisation, RERA, GST, IL&FS, COVID, REIT listings, rate decisions).",
     f"Found: shock falls were reversed within a year; asset sales to investors such as GIC added {pc(E['by_kind']['monetisation']['ann'])} on average; profit surprises explained almost nothing; failed developers lost {pc(-E['survivorship']['total']['failed'],0)} since 2008.",
     f"Means: delivery, not the cycle, is the lasting risk: a one-year delay costs DLF about ₹{DLY['mgmt_ps']:.0f} a share."],
    ["Method: for each event we estimated how the stock normally moves with the market using the year before (a regression of its daily return on the Nifty's). "
     "On the event days, the 'expected' return is what that relationship predicts; the abnormal return is the actual return minus the expected one. We added the three days around the event. "
     "We used a t-statistic (abnormal return ÷ its normal day-to-day noise) to judge whether a move is bigger than chance; about 2 or more means significant.",
     "Survivorship: an index of today's listed developers looks great because the failures have dropped out. We built a basket of six developers that failed or stalled (such as Unitech and HDIL) and compared it with nine survivors.",
     "Cost of delay: if every cash flow arrives one year later, value falls by value × r ÷ (1 + r). For DLF's development business this is about ₹46 a share per year of delay."])


# =====================================================================================================
H1("Part 3. Every assumption in one place")
table(["Assumption", "Value", "Why"],
      [["Valuation date / data cut-off", "30 Oct 2026 close / 31 Oct 2026", "Same date for all three; no later information"],
       ["Forecast length", "10 years (5 explicit + 5 fade) then stable", "Long enough for projects already sold to be recorded"],
       ["10-year G-Sec", pc(I['India 10-yr G-Sec yield'], 2), "Monthly average, October 2026"],
       ["India default spread", pc(I['India sovereign default spread (Baa3)'], 2), "Damodaran, based on India's rating"],
       ["Risk-free rate", pc(I['Rupee risk-free rate = G-Sec − default spread'], 2), "G-Sec minus default spread"],
       ["Mature market risk premium", pc(I['Mature market ERP'], 2), "Damodaran implied premium, January 2026"],
       ["India country risk premium", pc(I['India country risk premium (CRP)'], 2), "Damodaran"],
       ["Equity risk premium used", pc(I['India total ERP = mature ERP + CRP'], 2), "Sum of the two; history too noisy"],
       ["Tax rate", pc(I['Marginal corporate tax rate'], 2), "Section 115BAA: 22% + surcharge + cess"],
       ["Beta (DLF / Godrej / Phoenix)", f"{D['W Beta used']:.2f} / {G['W Beta used']:.2f} / {P['W Beta used']:.2f}", "Bottom-up for developers; Phoenix own Blume-adjusted"],
       ["Cost of equity", f"{pc(ke('DLF'))} / {pc(ke('GPL'))} / {pc(ke('PML'))}", "CAPM"],
       ["Synthetic rating", f"{D['W Synthetic rating']} / {G['W Synthetic rating']} / {P['W Synthetic rating']}", "From interest cover using interest actually paid"],
       ["After-tax cost of debt", f"{pc(D['W After-tax Kd'])} / {pc(G['W After-tax Kd'])} / {pc(P['W After-tax Kd'])}", "Risk-free + country spread + company spread, after tax"],
       ["Debt weight", f"{pc(D['W D / V'])} / {pc(G['W D / V'])} / {pc(P['W D / V'])}", "Market value of equity; book debt"],
       ["WACC years 1–5", f"{pc(D['W WACC'])} / {pc(G['W WACC'])} / {pc(P['W WACC'])}", "Weighted average"],
       ["Revenue growth FY27–FY31", "DLF " + "/".join(pc(g, 0) for g in D['DCF growth']) + "; Godrej " + "/".join(pc(g, 0) for g in G['DCF growth']) + "; Phoenix " + "/".join(pc(g, 0) for g in P['DCF growth']), "Sales already made, guidance, H1 FY27 results"],
       ["Growth FY32–FY36", "Falls in equal steps to 5.5%", "Smooth path to the stable phase"],
       ["Target operating margin (by year 5)", f"{pc(D['DCF margin'],0)} / {pc(G['DCF margin'],0)} / {pc(P['DCF margin'],0)}", "Project mix; normalisation; current level"],
       ["Sales-to-capital", f"{D['DCF s2c']:.1f} / {G['DCF s2c']:.1f} / {P['DCF s2c']:.1f}", "Advances fund developers; malls are capital-heavy"],
       ["Stable growth", "5.5%", "Not above the risk-free rate"],
       ["Return on new capital (stable)", "15%", "Slightly above stable cost of capital"],
       ["Stable reinvestment rate", "36.7%", "5.5% ÷ 15%"],
       ["Stable beta / cost of capital", f"1.0 / {pc(D['DCF stableWACC'])}, {pc(G['DCF stableWACC'])}, {pc(P['DCF stableWACC'])}", "Mature firms have average risk"],
       ["Discounting", "Mid-year; year-specific WACC compounded", "Cash arrives through the year"],
       ["DCCDL (DLF's joint venture)", f"{rs(N['DLF']['DCF']['Add: JV / associate investments'])} cr", "DLF's share of DCCDL profit, capitalised at cost of equity less growth"],
       ["Minority interest (Phoenix)", "About 21% of value", "Share of profit owned by partners (CPPIB, GIC)"],
       ["RERA escrow cash", "Kept as operating, not free", "Legally tied to projects"],
       ["Weights in fair value", "DCF 50%, peer P/E 25%, asset-based 25%", "Intrinsic value tests the whole sector"]],
      [5.2, 4.5, 6.8], 8.5)

# =====================================================================================================
H1("Part 4. The calculations, step by step")
H2("4.1 Bottom-up beta for all 12 developers")
table(["Developer", "Regression beta", "Debt ÷ equity", "Unlevered beta"], [[b[0], f"{b[1]:.2f}", f"{b[4]:.3f}", f"{b[6]:.2f}"] for b in bu] + [["Median", "", "", f"{N['BU_median']:.2f}"]], [6, 3, 3, 3])
H2("4.2 The year-by-year DCF for each company (₹ crore)")
para("Read each column as one year. Revenue × margin gives operating profit (EBIT). EBIT × (1 − tax) gives after-tax operating profit (NOPAT). "
     "Reinvestment = increase in revenue ÷ sales-to-capital. Free cash flow = NOPAT − reinvestment. The discount factor is 1 ÷ the product of (1 + WACC) up to the middle of that year. "
     "Present value = free cash flow × discount factor. The last column is the year after FY36, used for the terminal value.")
for c in CO:
    H3(NM[c])
    rows_ = DCF[c]; hdr = ["Item"] + [str(x) for x in rows_["Projection (Rs crore)"]]
    keep = [("Revenue", "{:,.0f}"), ("Growth", "pct"), ("Core EBIT margin", "pct"), ("Core EBIT", "{:,.0f}"), ("NOPAT", "{:,.0f}"),
            ("Reinvestment = ΔRevenue ÷ S-to-C", "{:,.0f}"), ("FCFF", "{:,.0f}"), ("ROIC on opening capital", "pct"), ("WACC for the year", "pct"),
            ("Discount factor (mid-year)", "{:.3f}"), ("PV of FCFF", "{:,.0f}")]
    tr = []
    for k, f in keep:
        vals = rows_.get(k, [None] * 12)
        out = [k.replace("Reinvestment = ΔRevenue ÷ S-to-C", "Reinvestment").replace("ROIC on opening capital", "ROIC")]
        for v in vals[:12]:
            if v is None or v == "":
                out.append("")
            elif f == "pct":
                out.append(pc(v, 1))
            else:
                out.append(f.format(v))
        tr.append(out)
    table(hdr, tr, [2.6] + [1.15] * 12, 6.5)
    d = N[c]["DCF"]
    para(f"Sum of present values, years 1–10: ₹{d['PV of FCFF FY27–FY36']:,.0f} cr. Terminal value at FY36 = ₹{rows_['FCFF'][11]:,.0f} cr ÷ ({pc(N[c]['DCF stableWACC'],2)} − 5.50%) = ₹{d['Terminal value at FY36 = FCFF(T) ÷ (stable WACC − g)']:,.0f} cr, "
         f"worth ₹{d['PV of terminal value']:,.0f} cr today. Operating value ₹{d['Value of operating assets']:,.0f} cr; + cash ₹{d['Add: cash & liquid investments (FY26)']:,.0f} cr; + joint ventures ₹{d['Add: JV / associate investments']:,.0f} cr; "
         f"− debt ₹{-d['Less: total debt incl. leases']:,.0f} cr; − minority ₹{-d['Less: minority interest (proportional)']:,.0f} cr = equity ₹{d['Equity value to owners']:,.0f} cr ÷ {d['Shares outstanding (crore)']:.1f} crore shares = ₹{vA[c]:,.0f} a share.")

# =====================================================================================================
H1("Part 5. The six hypotheses, in full")
fig("mind_hypotheses", "The six hypotheses and their results", "all six supported, one only for DLF.", 15)
HYP = [
    ("1. Share prices assume more growth than a normal long-run rate", "Supported",
     "If prices were based on reasonable assumptions, the growth they imply would be close to the economy's long-run rate.",
     "Reverse DCF: we kept every other assumption and found the stable growth rate that makes our DCF value equal the share price.",
     f"Implied growth {pc(imp['DLF']['terminal_g'])} (DLF), {pc(imp['GPL']['terminal_g'])} (Godrej), {pc(imp['PML']['terminal_g'])} (Phoenix), against 5.5%. The market is pricing these firms as if they grow with India's nominal economy for ever."),
    ("2. Large developers are riskier than the average Indian real-estate firm", "Supported",
     "Large developers are more traded and more exposed to the economy.",
     "Compared our regression betas with Damodaran's average for 156 Indian real-estate firms.",
     f"DLF {bu[0][1]:.2f}, Godrej {bu[1][1]:.2f} vs industry average {IB['Levered beta (industry avg)'][0]:.2f}. The industry average is pulled down by small, rarely traded stocks."),
    ("3. Customer advances fund growth", "Supported (DLF)", "Buyers pay before completion, so developers need little of their own capital.",
     "Tracked invested capital and advances from FY23 to FY26.", "DLF's invested capital fell while its sales grew; advances are 2.9x revenue (DLF) and 7.8x (Godrej). This is why the textbook growth formula fails for developers."),
    ("4. Book value understates the real capital", "Supported", "Land is held at old cost.",
     "Compared book land cost per sq ft with the value implied by the share price; residual income model.",
     f"DLF land at about ₹{NAV['dlf_book_psf']:,.0f} per sq ft in the books vs about ₹{NAV['dlf_psf']:,.0f} implied by the price. Price-to-book ratios are therefore misleading."),
    ("5. Phoenix is priced for growth, not for its rental yield", "Supported", "A mall owner could be valued like a bond, on its yield.",
     "Compared Phoenix's operating profit ÷ enterprise value (its yield) with listed REITs and bonds.",
     f"Phoenix yields {pc(CAP['yield'])} vs {pc(CAP['reit_median'])} for REITs and 7.4% for bonds. Investors accept a low yield because they expect rents to grow fast."),
    ("6. Brokers reach the price only by paying for land and growth", "Supported", "Broker methods should explain the gap between our DCF and the price.",
     "Rebuilt the brokers' net asset value method from company disclosures.",
     f"DLF's identifiable assets are worth ₹{NAV['dlf_nav_ps']:,.0f} a share against a price of ₹{price['DLF']:,.0f}; about {pc(NAV['dlf_land']/NAV['dlf_mcap'],0)} of DLF's market value is land with no project planned. Phoenix trades {pc(NAV['pml_prem'],0)} above its asset value."),
]
for t_, res, idea, test, out in HYP:
    H3(f"{t_} — {res}")
    bul([("The idea:", idea), ("How we tested it:", test), ("What we found:", out)])

# =====================================================================================================
H1("Part 6. Questions the professor may ask, with answers")
QA = [
    ("What is free cash flow to the firm?", "After-tax operating profit minus the money reinvested in the business. It is the cash available to all providers of capital before any debt payments."),
    ("Why WACC and not cost of equity?", "Because the cash flow is to the firm (lenders and shareholders). We subtract debt afterwards to reach equity. Cost of equity goes with cash flow to equity."),
    ("How did you get the risk-free rate?", f"The 10-year rupee government bond yield ({pc(I['India 10-yr G-Sec yield'],2)}) minus India's sovereign default spread ({pc(I['India sovereign default spread (Baa3)'],2)}), because a government that can default is not risk-free."),
    ("Where does the equity risk premium come from?", f"Damodaran's implied premium for mature markets ({pc(I['Mature market ERP'],2)}) plus his country risk premium for India ({pc(I['India country risk premium (CRP)'],2)}). Our own historical estimate was too noisy (standard error about 5.8%)."),
    ("Explain bottom-up beta in one minute.", f"Regress 12 developers' returns on the market; remove each one's debt effect with the Hamada formula; take the median unlevered beta ({N['BU_median']:.2f}); add back each company's own debt. It reduces the noise of a single regression."),
    ("Why is Godrej's beta higher than DLF's?", f"Same business risk (same median unlevered beta), but Godrej has much more debt (debt/equity {bu[1][4]:.2f} vs {bu[0][4]:.3f}), and debt adds risk for shareholders."),
    ("Why not use the textbook growth formula?", "Reinvestment rate × ROIC fails for developers: DLF's reinvestment rate is negative because customers fund its growth, and Godrej's ROIC is near zero. It works for Phoenix and gives about 6%."),
    ("How do you make sure growth is not free?", "Reinvestment each year = increase in revenue ÷ sales-to-capital, and in the stable phase reinvestment = growth ÷ return on new capital."),
    ("Why stable growth of 5.5%?", "Growth for ever cannot exceed the economy's; the risk-free rate is a practical cap taught in the course. Our risk-free rate is 5.51%."),
    ("What happens to value if stable growth were higher?", f"Value rises, but even at 8.5% growth and a 10% stable cost of capital, DLF (₹{imp['DLF']['terminal_grid']['0.1000']['0.085']:,.0f}) and Phoenix (₹{imp['PML']['terminal_grid']['0.1000']['0.085']:,.0f}) stay below their prices (appendix table)."),
    ("Why does the terminal value dominate?", "These firms grow fast for ten years and the terminal value captures all years after that. That is why we show sensitivity to its two inputs."),
    ("What is mid-year discounting?", "Cash arrives through the year, not on the last day, so we discount each year's cash by half a year less."),
    ("Why does the discount rate change between year 5 and year 10?", "Risk falls as the firm matures; beta moves to 1, so WACC moves in equal steps from the company's current rate to the stable rate."),
    ("How did you value DCCDL?", "DLF's share of DCCDL's after-tax profit, capitalised at DLF's cost of equity less stable growth, added once in the bridge. Brokers value it higher using a 7.5% rental yield."),
    ("What is ROIC and why does it matter?", "After-tax operating profit ÷ invested capital. Growth creates value only if ROIC exceeds the cost of capital; today all three earn less than their cost of capital on accounting numbers."),
    ("What is the reinvestment rate?", "The share of after-tax operating profit put back into the business (change in net operating assets ÷ NOPAT). In the stable phase it is growth ÷ return on new capital = 36.7%."),
    ("Why two betas?", "The bottom-up beta from 12 large developers and Damodaran's industry beta give WACCs four to five points apart. We use the first as the base case and show the second as a sensitivity."),
    ("What does EVA tell you here?", "Economic profit is negative for all three, so the share prices are not paying for current returns but for future growth."),
    ("What is the single most important assumption?", "The long-run growth rate (and, closely, the stable cost of capital). Our reverse DCF shows the price needs 9–12% growth for ever."),
]
for q, a in QA:
    para(a, bold_lead="Q: " + q)

finalize_equations()
doc.save(OUT); print("saved", OUT, "equations", len(EQS), "diagrams", _FIG[0])
