"""
Recalculates ICICI_Bank_Risk_Analysis_FY2026.xlsx (Python 'formulas' engine) and
exports every number the slide deck needs into data.json, so the deck and the
workbook can never disagree. Macro / industry figures that are not in the
workbook are added at the bottom with their sources.
"""
import json, os, re, datetime
import formulas
from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
XL = os.path.join(ROOT, "model", "ICICI_Bank_Risk_Analysis_FY2026.xlsx")

model = formulas.ExcelModel().loads(XL).finish()
sol = model.calculate()
V = {}
for k, v in sol.items():
    key = re.sub(r"^'?\[.*?\]", "", k).replace("'", "").upper()
    try:
        V[key] = v.value[0, 0]
    except Exception:
        pass
wb = load_workbook(XL)


def val(sheet, ref):
    k = f"{sheet.upper()}!{ref}"
    x = V.get(k, wb[sheet][ref].value)
    if hasattr(x, "item"):
        x = x.item()
    if isinstance(x, (datetime.date, datetime.datetime)):
        return x.strftime("%Y-%m-%d")
    if isinstance(x, str) and x.startswith("#"):
        raise ValueError(f"{sheet}!{ref} = {x}")
    return x


def row_of(sheet, label, col="A", start=1):
    ws = wb[sheet]
    for r in range(start, ws.max_row + 1):
        v = ws[f"{col}{r}"].value
        if isinstance(v, str) and v.strip() == label:
            return r
    raise KeyError(f"{sheet}: '{label}' not found")


def series(sheet, label, cols, col="A", start=1):
    r = row_of(sheet, label, col, start)
    out = []
    for c in cols:
        x = val(sheet, f"{c}{r}")
        out.append(None if (x is None or x == "n.a.") else x)
    return out


Y5 = "CDEFG"
D = {"years": ["FY22", "FY23", "FY24", "FY25", "FY26"]}
inp = lambda lab: series("Inputs", lab, Y5)
D["inputs"] = {k: inp(l) for k, l in {
    "deposits": "Deposits", "advances": "Advances (net)", "total_assets": "Total assets",
    "net_worth": "Net worth (capital + ESOP + reserves)", "nii": "Net interest income",
    "non_ii": "Non-interest income (excluding treasury)", "opex": "Operating expenses",
    "cop": "Core operating profit (reported)", "prov": "Provisions (excluding tax)", "pat": "Profit after tax (reported)",
    "gnpa": "Gross NPAs (net of write-offs)", "nnpa": "Net NPAs", "gnpa_r": "Gross NPA ratio", "nnpa_r": "Net NPA ratio",
    "pcr": "Provision coverage ratio (reported)", "crar": "Total capital adequacy ratio (CRAR)", "tier1": "Tier-1 ratio",
    "cet1": "CET1 ratio", "nim": "Net interest margin", "roe": "Return on average equity", "casa": "Average CASA ratio (Q4 average)",
    "bb": "Performing corporate borrowers rated BB and below (fund + non-fund)", "restr": "Borrowers under resolution (fund-based, excl. NPAs)",
    "contingency": "Contingency provision held",
}.items()}
cr = lambda lab: series("Credit_Risk", lab, Y5)
D["credit"] = {"ccost": cr("Credit cost (provisions / average advances)"),
               "gnpa_yoy": cr("Change in gross NPAs (YoY)"),
               "bb_pct": cr("BB-and-below book (% of net advances)")}
mv = lambda lab: series("Credit_Risk", lab, "CD")
D["npa_move"] = {k: mv(l) for k, l in {
    "open": "Opening gross NPAs", "add": "Add: additions (gross slippage)", "upg": "Less: upgradations", "rec": "Less: recoveries",
    "two": "Less: technical / prudential write-offs", "wo": "Less: other write-offs", "close": "Closing gross NPAs (reported)",
    "slip": "Gross slippage ratio", "netslip": "Net slippage ratio", "cure": "Recovery + upgrade rate", "wrate": "Write-off rate",
    "gnpa_adv": "Gross NPA ratio (advances basis)"}.items()}
# sectors
r0 = row_of("Credit_Risk", "C. Sector-wise gross NPAs (advances basis)") + 2
sec = []
for r in range(r0, r0 + 7):
    sec.append({"name": val("AR_Notes", wb["Credit_Risk"][f"A{r}"].value.split("!")[1]),
                "g25": val("Credit_Risk", f"C{r}"), "g26": val("Credit_Risk", f"D{r}"),
                "share_adv": val("Credit_Risk", f"F{r}"), "share_gnpa": val("Credit_Risk", f"G{r}")})
D["sectors"] = sec
D["conc"] = {k: series("Credit_Risk", l, "CD", start=r0 + 8) for k, l in {
    "top20": "Top 20 borrowers (% of total exposure)", "top20nb": "Top 20 non-bank borrowers (% of total exposure)",
    "top10grp": "Top 10 borrower groups (% of total exposure)", "top20npa": "Top 20 NPA accounts (% of gross NPAs)",
    "retail_gnpa": "Retail gross NPA ratio"}.items()}
# liquidity
L5 = "BCDEF"
D["lcr"] = {"q": ["Q4 FY25", "Q1 FY26", "Q2 FY26", "Q3 FY26", "Q4 FY26"],
            "lcr": series("Liquidity_Risk", "LCR (recomputed)", L5),
            "hqla": series("Liquidity_Risk", "HQLA (Rs crore)", L5),
            "nco": series("Liquidity_Risk", "Net cash outflows (Rs crore)", L5),
            "surplus": series("Liquidity_Risk", "Surplus HQLA over 100% LCR (Rs crore)", L5)}
D["funding"] = {"ldr": series("Liquidity_Risk", "Loan-to-deposit ratio", L5),
                "dep_g": series("Liquidity_Risk", "Deposit growth (YoY)", L5),
                "adv_g": series("Liquidity_Risk", "Advances growth (YoY)", L5),
                "dep_share": series("Liquidity_Risk", "Deposits as % of deposits + borrowings", L5)}
g0 = row_of("Liquidity_Risk", "Bucket") + 1
gap = []
for r in range(g0, g0 + 11):
    gap.append({"bucket": val("AR_Notes", wb["Liquidity_Risk"][f"A{r}"].value.split("!")[1]),
                "inflow": val("Liquidity_Risk", f"D{r}"), "outflow": val("Liquidity_Risk", f"G{r}"),
                "gap": val("Liquidity_Risk", f"H{r}"), "cum": val("Liquidity_Risk", f"I{r}"),
                "cum_pct": val("Liquidity_Risk", f"K{r}"), "limit": val("Liquidity_Risk", f"L{r}"),
                "status": val("Liquidity_Risk", f"M{r}")})
D["gap"] = gap
D["gap_util"] = val("Liquidity_Risk", f"K{row_of('Liquidity_Risk', 'Worst utilisation of RBI tolerance limit (first 30 days)')}")
# IRR
i0 = row_of("Interest_Rate_Risk", "Bucket") + 1
D["irr"] = [{"bucket": val("AR_Notes", wb["Interest_Rate_Risk"][f"A{r}"].value.split("!")[1]),
             "rsa": val("Interest_Rate_Risk", f"B{r}"), "rsl": val("Interest_Rate_Risk", f"C{r}"),
             "gap": val("Interest_Rate_Risk", f"D{r}"), "dnii": val("Interest_Rate_Risk", f"G{r}")} for r in range(i0, i0 + 8)]
irr = lambda lab: val("Interest_Rate_Risk", f"B{row_of('Interest_Rate_Risk', lab)}")
D["irr_sum"] = {"gap_ratio": irr("One-year gap as % of total assets"), "rsa_rsl": irr("RSA / RSL (one year)"),
                "ear": irr("EaR: +100 bp parallel shock (Rs crore)"), "ear_pct": irr("EaR (+100 bp) as % of NII"),
                "fv": irr("AFS + FVTPL book (Rs crore)"), "mtm100": irr("MTM loss for +100 bp (Rs crore)"),
                "mtm200": irr("MTM loss for +200 bp (Rs crore)"), "mtm200_pct": irr("MTM loss (+200 bp) as % of CET1 capital"),
                "htm": irr("Memo: HTM book not marked to market (Rs crore)"), "gap_total": val("Interest_Rate_Risk", f"D{row_of('Interest_Rate_Risk', 'Total within one year')}")}
D["inv_mix"] = {k: val("AR_Notes", f"D{row_of('AR_Notes', l)}") / 10 for k, l in {
    "HTM": "Held to maturity (HTM)", "AFS": "Available for sale (AFS)", "FVTPL - HFT": "FVTPL - held for trading",
    "FVTPL - other": "FVTPL - non-HFT", "Subsidiaries": "Subsidiaries, associates and JVs (at cost)"}.items()}
D["capital"] = {k: [val("AR_Notes", f"C{row_of('AR_Notes', l)}"), val("AR_Notes", f"D{row_of('AR_Notes', l)}")] for k, l in {
    "cet1": "Common Equity Tier 1 capital", "t2": "Tier 2 capital", "tot": "Total capital", "rwa": "Total risk-weighted assets",
    "lev": "Leverage ratio (reported)"}.items()}
# market
mk = lambda lab: val("Market_Risk", f"B{row_of('Market_Risk', lab)}")
D["var"] = {k: mk(l) for k, l in {
    "from": "Window start date", "to": "Window end date", "mean": "Mean daily log return", "sd": "Standard deviation of daily returns",
    "vol": "Annualised volatility", "min": "Worst daily return in window", "max": "Best daily return in window",
    "beta": "Beta vs NIFTY 50", "corr": "Correlation with NIFTY 50", "hv99": "Historical VaR 99% (% of position)",
    "hv95": "Historical VaR 95% (% of position)", "pv99": "Parametric (normal) VaR 99% (% of position)",
    "pv95": "Parametric (normal) VaR 95% (% of position)", "es": "Historical Expected Shortfall 97.5% (% of position)",
    "hv99_rs": "Historical VaR 99% (Rs)", "pv99_rs": "Parametric VaR 99% (Rs)", "es_rs": "Expected Shortfall 97.5% (Rs)",
    "hv99_10": "Historical VaR 99%, 10-day (% of position)", "hv99_10rs": "Historical VaR 99%, 10-day (Rs)",
    "worst": "Worst daily return in full sample", "worst_d": "Date of worst daily return",
    "n_px": "Price observations", "n_ret": "Return observations"}.items()}
px = wb["Price_Data"]
prices, rets = [], []
for r in range(5, px.max_row + 1):
    d = px[f"A{r}"].value
    if d is None:
        continue
    prices.append([d.strftime("%Y-%m-%d"), px[f"B{r}"].value, px[f"D{r}"].value])
    if r > 5:
        rets.append(val("Price_Data", f"C{r}"))
D["prices"] = prices
win = rets[-250:]
lo, hi, step = -0.05, 0.06, 0.005
bins = []
x = lo
while x < hi - 1e-12:
    cnt = sum(1 for v in win if x <= v < x + step)
    bins.append([round(x * 100, 1), round((x + step) * 100, 1), cnt])
    x += step
D["hist"] = bins
bt = wb["Backtest"]
D["backtest"] = [[val("Backtest", f"A{r}"), val("Backtest", f"B{r}"), val("Backtest", f"C{r}"), val("Backtest", f"D{r}")] for r in range(5, 255)]
bts = lambda lab: val("Backtest", f"G{row_of('Backtest', lab, col='F')}")
D["bt"] = {k: bts(l) for k, l in {"T": "Observations (T)", "x": "Exceptions (x)", "exp": "Expected exceptions (T x p)",
                                     "rate": "Observed exception rate", "lr": "Kupiec likelihood-ratio statistic",
                                     "crit": "Critical value (chi-square, 1 d.f.)", "kres": "Kupiec result", "zone": "Basel traffic-light zone"}.items()}
# stress
cs = "Capital_Stress"
D["stress_base"] = {k: val(cs, f"B{row_of(cs, l)}") for k, l in {
    "cet1": "CET1 capital", "totcap": "Total capital (CET1 + AT1 + Tier 2)", "rwa": "Risk-weighted assets", "gadv": "Gross advances",
    "tax": "Effective tax rate (FY2026)", "cet1_r": "CET1 ratio", "crar": "Total CRAR"}.items()}
D["scen"] = {k: series(cs, l, "BCDE") for k, l in {
    "shk": "Additional GNPA (% of gross advances)", "lgd": "Provision on new NPAs", "bp": "Parallel yield shock on AFS + FVTPL",
    "cl": "Credit loss, pre-tax", "ml": "Market (MTM) loss, pre-tax", "tl": "Total loss, post-tax", "cet1r": "Stressed CET1 ratio",
    "crar": "Stressed total CRAR", "hd": "Headroom over minimum CET1 (pp)", "res": "Result"}.items()}
gh = row_of(cs, "Additional GNPA (% of gross advances)  /  provision rate ->")
D["grid"] = {"lgd": [val(cs, f"{c}{gh}") for c in "BCDEFG"],
             "rows": [[val(cs, f"A{r}")] + [val(cs, f"{c}{r}") for c in "BCDEFG"] for r in range(gh + 1, gh + 11)]}
D["reverse"] = {"lgd": series(cs, "Provision rate (input)", "BCDE"),
                "cet1": series(cs, "Additional GNPA that breaches CET1 minimum (% of advances)", "BCDE"),
                "mult": series(cs, "...as a multiple of the current GNPA ratio (advances basis)", "BCDE"),
                "crar": series(cs, "Additional GNPA that breaches total CRAR minimum (% of advances)", "BCDE")}
# peers
D["peers"] = [[val("Peers", f"{c}{r}") for c in "ABCDEFGI"] for r in range(5, 10)]
D["peer_median"] = [val("Peers", f"{c}10") for c in "BCDEFG"]
# dashboard
db = wb["Dashboard"]
dash = []
for r in range(5, db.max_row + 1):
    a, b = db[f"A{r}"].value, db[f"B{r}"].value
    if isinstance(a, int) and b:
        dash.append({"n": a, "metric": b, "value": val("Dashboard", f"C{r}"), "better": db[f"D{r}"].value,
                     "green": val("Dashboard", f"E{r}"), "amber": val("Dashboard", f"F{r}"), "status": val("Dashboard", f"G{r}"),
                     "fmt": db[f"C{r}"].number_format})
    elif b and not a and db[f"C{r}"].value is None and r < 25:
        dash.append({"section": b})
D["dashboard"] = dash
w0 = row_of("Dashboard", "Item", col="B") + 1
D["watch"] = [{"item": db[f"B{r}"].value, "value": val("Dashboard", f"C{r}"), "unit": db[f"D{r}"].value, "why": db[f"H{r}"].value}
              for r in range(w0, w0 + 7)]
rc = wb["Reconciliation"]
D["recon"] = {"n": val("Reconciliation", f"C{row_of('Reconciliation', 'Number of checks', col='B')}"),
              "ok": val("Reconciliation", f"C{row_of('Reconciliation', 'Checks passed', col='B')}")}

# --------------------------------------------- figures NOT in the workbook
D["loan_mix"] = {"source": "ICICI Bank Annual Report 2025-26, MD&A p.129 (Rs billion, net advances)",
                 "labels": ["Retail", "Business banking", "Corporate & others", "Rural", "Overseas"],
                 "fy25": [7172.23, 2633.67, 2520.51, 783.40, 307.85], "fy26": [7847.57, 3271.48, 2983.17, 1013.76, 422.95]}
D["exposure_ind"] = {"source": "ICICI Bank Annual Report 2025-26, MD&A p.128 (% of total exposure, 31-Mar-2026)",
                     "labels": ["Retail finance", "Services - finance", "Wholesale/retail trade", "Banks", "Services - non-finance",
                                "Rural retail", "Electronics & engineering", "Construction", "Petroleum & petrochem", "Real estate"],
                     "pct": [36.1, 7.1, 7.0, 4.8, 4.8, 3.9, 3.9, 3.3, 3.1, 2.9]}
D["macro"] = {
    "gdp": {"years": ["FY24", "FY25", "FY26"], "growth": [7.3, 7.2, 7.8],
            "source": "MoSPI / PIB national accounts release, Sep-2026 (base 2022-23); FY26 first published at 7.7% in Jun-2026"},
    "repo": {"dates": ["Jan-25", "Feb-25", "Apr-25", "Jun-25", "Dec-25", "Apr-26"], "rate": [6.50, 6.25, 6.00, 5.50, 5.25, 5.25],
             "source": "RBI Monetary Policy Statements; RBI Annual Report 2025-26 (cumulative 100 bp cut in FY26)"},
    "cpi_fy26": 2.1, "cpi_source": "RBI MPC resolution Feb-2026 (FY26 estimate); CPI hit an all-time low in Oct-2025",
    "nonfood_credit": {"labels": ["Mar-25", "Mar-26"], "growth": [10.9, 15.9], "source": "RBI sectoral deployment of bank credit, Mar-2026 (released 30-Apr-2026)"},
    "scb_gnpa": {"labels": ["Mar-24", "Mar-25", "Mar-26"], "gnpa": [2.8, 2.3, 1.8], "source": "RBI Financial Stability Report, Jun-2026"},
    "scb_crar": 17.7, "scb_cet1": 15.3, "scb_agri_gnpa": 5.1, "fsr_base_2028": 1.9, "fsr_adv1": 3.8, "fsr_adv2": 5.1,
}
os.makedirs(os.path.join(ROOT, "build"), exist_ok=True)
json.dump(D, open(os.path.join(ROOT, "build", "data.json"), "w"), indent=1, default=str)
print("exported", len(json.dumps(D, default=str)), "bytes; recon", D["recon"], "dash", sum(1 for d in dash if "n" in d))
