"""
Builds ICICI_Bank_Risk_Analysis_FY2026.xlsx

Every hard-coded number below is copied from a public source listed in the
'Sources' sheet (S1..S14). Every analytical number in the workbook is an Excel
formula, so the file recalculates if an input or assumption is changed.

Run from the repository root:  python scripts/fetch_prices.py  then  python scripts/build_workbook.py
"""
import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.comments import Comment

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "model", "ICICI_Bank_Risk_Analysis_FY2026.xlsx")

# ---------------------------------------------------------------- styles
FN = "Arial"
F_TXT = Font(name=FN, size=10)
F_B = Font(name=FN, size=10, bold=True)
F_T = Font(name=FN, size=14, bold=True)
F_I = Font(name=FN, size=9, italic=True)
F_IN = Font(name=FN, size=10, color="0000FF")      # hard-coded input
F_LK = Font(name=FN, size=10, color="008000")      # link to another sheet
F_CA = Font(name=FN, size=10, color="000000")      # calculation
THIN = Side(style="thin")
B_BOT = Border(bottom=THIN)
B_TOP = Border(top=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")

NUM = '#,##0;(#,##0);"-"'
NUM1 = '#,##0.0;(#,##0.0);"-"'
NUM2 = '#,##0.00;(#,##0.00);"-"'
PCT = '0.00%;(0.00%);"-"'
PCT1 = '0.0%;(0.0%);"-"'
DEC4 = '0.0000;(0.0000);"-"'
YRS = ["FY2022", "FY2023", "FY2024", "FY2025", "FY2026"]
YC = ["C", "D", "E", "F", "G"]          # year columns on Inputs / 5-year tables

wb = Workbook()
wb.remove(wb.active)


def sheet(name, widths):
    ws = wb.create_sheet(name)
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    ws.sheet_view.showGridLines = False
    return ws


def put(ws, ref, value, kind="txt", fmt=None, bold=False, note=None, wrap=False):
    c = ws[ref]
    c.value = value
    if kind == "in":
        c.font = Font(name=FN, size=10, color="0000FF", bold=bold)
    elif kind == "lk":
        c.font = Font(name=FN, size=10, color="008000", bold=bold)
    elif kind == "ca":
        c.font = Font(name=FN, size=10, bold=bold)
    elif kind == "t":
        c.font = F_T
    elif kind == "i":
        c.font = F_I
    else:
        c.font = F_B if bold else F_TXT
    if fmt:
        c.number_format = fmt
    if note:
        c.comment = Comment(note, "Analyst")
    if wrap:
        c.alignment = WRAP
    return c


def header(ws, row, labels, start_col=1):
    for i, lab in enumerate(labels):
        col = chr(ord("A") + start_col - 1 + i)
        c = put(ws, f"{col}{row}", lab, bold=True)
        c.border = B_BOT
        c.alignment = Alignment(horizontal="left" if i == 0 else "right", wrap_text=True, vertical="bottom")


def title(ws, text, sub):
    put(ws, "A1", text, "t")
    put(ws, "A2", sub, "i")


# ======================================================================
# 1. COVER
# ======================================================================
cv = sheet("Cover", {"A": 4, "B": 28, "C": 90})
put(cv, "B2", "ICICI Bank Limited", "t")
put(cv, "B3", "Risk Profile Analysis - Credit, Liquidity, Interest Rate, Market and Capital Risk", bold=True)
put(cv, "B5", "Entity / basis"); put(cv, "C5", "ICICI Bank Limited, standalone (Indian GAAP), as published")
put(cv, "B6", "Balance sheet date"); put(cv, "C6", "31 March 2026 (FY2026). Five-year history FY2022 - FY2026.")
put(cv, "B7", "Market data date"); put(cv, "C7", "Daily prices to 04 December 2026 (latest available when built)")
put(cv, "B8", "Currency / units"); put(cv, "C8", "Indian Rupees. Rs crore unless stated. Sheet 'AR_Notes' keeps Rs million exactly as the Annual Report prints it.")
put(cv, "B9", "Prepared by"); put(cv, "C9", "")
put(cv, "B10", "Purpose"); put(cv, "C10", "Academic / educational analysis based only on public information. Not investment advice.")

put(cv, "B12", "Colour convention", bold=True)
put(cv, "B13", "Blue text", "in"); put(cv, "C13", "Hard-coded number copied from a public source (source ID in the 'Source' column) or an analyst assumption")
put(cv, "B14", "Black text", "ca"); put(cv, "C14", "Formula / calculation within the same sheet")
put(cv, "B15", "Green text", "lk"); put(cv, "C15", "Formula that links to another sheet")

put(cv, "B17", "Contents", bold=True)
contents = [
    ("Dashboard", "One-page risk summary: each metric against its threshold with a Green / Amber / Red status"),
    ("Assumptions", "Every assumption and threshold, with its value, reason and source"),
    ("Sources", "Register of source documents (S1 - S14) with page references and links"),
    ("Inputs", "Five-year standalone financials and ratios (Rs crore), as published"),
    ("AR_Notes", "Detailed FY2025 / FY2026 notes from the Annual Report (Rs million): capital, LCR, NPA movement, sectors, maturity buckets, investments"),
    ("Credit_Risk", "Asset quality trend, provision coverage, credit cost, slippage, sector NPAs, concentration"),
    ("Liquidity_Risk", "LCR trend, funding profile, deposit concentration, structural liquidity gap vs RBI tolerance limits"),
    ("Interest_Rate_Risk", "Repricing gap and earnings-at-risk for a 100 bp rate shock; MTM sensitivity of the AFS/FVTPL book"),
    ("Market_Risk", "Value-at-Risk (historical, parametric) and Expected Shortfall on the ICICI Bank share; data validation"),
    ("Backtest", "Rolling 250-day VaR backtest, Kupiec test and Basel traffic-light zone"),
    ("Capital_Stress", "Stress scenarios, sensitivity grid and reverse stress test on CET1 / CRAR"),
    ("Peers", "FY2026 benchmarking against HDFC Bank, Axis Bank, Kotak Mahindra Bank and SBI"),
    ("Reconciliation", "Cross-verification of key numbers across independent sources and internal arithmetic checks"),
    ("Price_Data", "Daily adjusted closing prices and log returns (ICICI Bank, NIFTY 50)"),
]
for i, (s, d) in enumerate(contents):
    put(cv, f"B{18+i}", s); put(cv, f"C{18+i}", d)

# ======================================================================
# 2. SOURCES
# ======================================================================
so = sheet("Sources", {"A": 6, "B": 60, "C": 40, "D": 70})
title(so, "Source register", "Every blue input cell carries one of these IDs. 'Primary' = published by the bank / regulator itself.")
header(so, 4, ["ID", "Document", "Pages / section used", "Link"])
sources = [
    ("S1", "ICICI Bank - Performance Review: Quarter ended March 31, 2026 (press release, 18-Apr-2026). Primary.", "Whole release; summary P&L and balance sheet", "https://www.icici.bank.in/about-us/news-room/2026/performance-review-quarter-ended-march-31-2026"),
    ("S2", "ICICI Bank - Audited standalone financial results Q4 FY2026, NSE filing 18-Apr-2026. Primary.", "pp. 3-6 (results, analytical ratios, NPA ratios, balance sheet, cash flow)", "https://nsearchives.nseindia.com/corporate/ICICI2022_18042026151613_NSEBSE_18042026.pdf"),
    ("S3", "ICICI Bank - Annual Report 2025-26. Primary.", "p.4-5 highlights; p.118-129 MD&A; p.135 ten-year indicators; Schedule 18: p.172 capital, p.173-174 LCR, p.178 maturity pattern, p.183 investments, p.198-199 NPA movement, p.210-212 concentration & sector NPAs", "https://www.icici.bank.in/content/dam/icicibank/managed-assets/docs/investor/annual-reports/2026/ICICI-BankAR2025-2026.pdf"),
    ("S4", "ICICI Bank - Performance Review: Quarter ended March 31, 2025. Primary.", "Asset quality, capital, CASA, summary financials", "https://www.icici.bank.in/about-us/news-room/2025/performance-review-quarter-ended-march-31-2025"),
    ("S5", "ICICI Bank - Performance Review: Quarter ended March 31, 2024. Primary.", "Asset quality, capital, CASA, summary financials", "https://www.icici.bank.in/about-us/news-room/2024/performance-review-quarter-ended-march-31-2024"),
    ("S6", "ICICI Bank - Performance Review: Quarter ended March 31, 2023 (includes FY2022 comparatives). Primary.", "Asset quality, capital, CASA, summary financials FY2022-FY2023", "https://www.icici.bank.in/about-us/news-room/2023/performance-review-quarter-ended-march-thirty-one-two-zero-two-three"),
    ("S7", "ICICI Bank Form 6-K (SEC), April 2023 - FY2022 gross NPA ratio 3.60%. Read via search summary; re-check against the Q4-2022 release.", "Gross NPA ratio at 31-Mar-2022", "https://www.sec.gov/Archives/edgar/data/1103838/000095010323006093/dp192557_6k-1.htm"),
    ("S8", "Axis Bank - Q4 FY2026 results page. Primary.", "Asset quality, capital, LCR", "https://www.axis.bank.in/quarterly-results/2025-2026/q4/index.html"),
    ("S9", "HDFC Bank Q4 FY2026 - press coverage of results (Business Standard / Angel One / Zee Business). Secondary.", "GNPA, NNPA, CRAR, CET1, LCR", "https://www.zeebiz.com/companies/news-hdfcbank-q4fy26-results-earnings-apr-18-profit-interest-income-vs-expectations-393845"),
    ("S10", "Kotak Mahindra Bank Q4 FY2026 - press coverage of results (Business Today / Kotak Neo). Secondary.", "GNPA, NNPA, PCR, CRAR, CET1", "https://www.businesstoday.in/markets/stocks/story/kotak-mahindra-bank-q4-results-dividend-announced-check-earnings-summary-528566-2026-05-02"),
    ("S11", "State Bank of India Q4 FY2026 - press coverage of results (Outlook Business / Groww). Secondary.", "GNPA, NNPA, PCR, CRAR, CET1", "https://www.outlookbusiness.com/corporate/sbi-q4fy26-net-profit-rises-56-yoy-1735-dividend-announced"),
    ("S12", "RBI - Liquidity Risk Management by Banks, circular dated 07-Nov-2012. Primary.", "Tolerance limits for net cumulative negative mismatches (5%, 10%, 15%, 20%)", "https://www.rbi.org.in/Scripts/NotificationUser.aspx?Id=7680&Mode=0"),
    ("S13", "Yahoo Finance daily prices via the Python 'yfinance' package: ICICIBANK.NS and ^NSEI, adjusted close, downloaded 05-Dec-2026.", "01-Nov-2023 to 04-Dec-2026", "https://finance.yahoo.com/quote/ICICIBANK.NS/history"),
    ("S14", "ICICI Bank Q4 FY2026 earnings call transcript, NSE filing 24-Apr-2026. Primary.", "Context only (LCR commentary)", "https://nsearchives.nseindia.com/corporate/ICICI2022_24042026135323_NSEBSE_24042026.pdf"),
]
for i, (a, b, c, d) in enumerate(sources):
    r = 5 + i
    put(so, f"A{r}", a, bold=True); put(so, f"B{r}", b, wrap=True); put(so, f"C{r}", c, wrap=True); put(so, f"D{r}", d, wrap=True)

# ======================================================================
# 3. ASSUMPTIONS
# ======================================================================
asm = sheet("Assumptions", {"A": 6, "B": 46, "C": 12, "D": 10, "E": 90})
title(asm, "Assumptions and thresholds", "Blue values can be changed; every dependent formula updates. Reasons are written so they can be defended in an interview.")
header(asm, 4, ["ID", "Assumption", "Value", "Unit", "Reason / basis"])
A = {}
AID = {}
assumptions = [
    # key, label, value, fmt, unit, reason
    ("sec", "MARKET RISK (VaR)", None, None, None, None),
    ("pos", "Position size for VaR illustration", 10_000_000, NUM, "Rs", "Rs 1 crore long position in ICICI Bank shares. VaR scales linearly with position, so Rs 1 crore makes the rupee figures easy to read."),
    ("conf", "VaR confidence level (main)", 0.99, PCT1, "%", "99% is the Basel / RBI standard for regulatory market-risk VaR."),
    ("conf95", "VaR confidence level (secondary)", 0.95, PCT1, "%", "95% is commonly used for internal daily limits; shown for comparison."),
    ("es_conf", "Expected Shortfall confidence level", 0.975, PCT1, "%", "Basel FRTB replaced 99% VaR with 97.5% Expected Shortfall, which captures the size of tail losses, not just their threshold."),
    ("win", "Look-back window (trading days)", 250, NUM, "days", "About one trading year; the Basel minimum observation period for VaR is one year."),
    ("hold", "Holding period for scaled VaR", 10, NUM, "days", "Basel uses a 10-day holding period; scaled with the square-root-of-time rule (assumes i.i.d. returns)."),
    ("tdays", "Trading days per year", 250, NUM, "days", "Used to annualise volatility."),
    ("bt_p", "Backtest expected exception probability", 0.01, PCT1, "%", "Equals 1 minus the 99% confidence level."),
    ("bt_alpha", "Kupiec test significance level", 0.05, PCT1, "%", "Standard 5% significance; critical value from the chi-square distribution with 1 degree of freedom."),
    ("big", "Large daily move flag", 0.08, PCT1, "%", "Data-validation rule: any |log return| above 8% is flagged for manual review (possible bad tick or corporate action)."),
    ("sec", "INTEREST RATE RISK", None, None, None, None),
    ("shock", "Parallel interest rate shock", 0.01, PCT, "%", "100 basis points is the conventional shock for earnings-at-risk reporting."),
    ("dur", "Modified duration of AFS + FVTPL book", 2.5, NUM1, "years", "NOT disclosed by the bank. Assumed 2.5 years for a bank trading/AFS book dominated by government securities. Sensitivity is linear: halve the duration and the MTM loss halves."),
    ("sec", "CAPITAL STRESS TEST", None, None, None, None),
    ("lgd_b", "Provision on new NPAs - Baseline", 0.60, PCT1, "%", "Below the bank's current PCR of 75.8%; new NPAs are usually under-provisioned in the first year."),
    ("lgd_m", "Provision on new NPAs - Moderate", 0.65, PCT1, "%", "Mid-point between baseline and severe."),
    ("lgd_s", "Provision on new NPAs - Severe", 0.70, PCT1, "%", "Close to the current PCR, i.e. the bank provides on new NPAs as conservatively as on its existing book."),
    ("shk_b", "Additional GNPA (% of gross advances) - Baseline", 0.005, PCT, "%", "About one year of FY2026 net NPA additions (Rs 76.55 bn = ~0.49% of advances, AR p.129)."),
    ("shk_m", "Additional GNPA (% of gross advances) - Moderate", 0.02, PCT, "%", "About four years of current net additions, or ~1.4x the FY2026 gross slippage ratio arriving in a single year."),
    ("shk_s", "Additional GNPA (% of gross advances) - Severe", 0.04, PCT, "%", "Roughly triples the current GNPA ratio (1.44% -> ~5.4%), a severe but plausible system-wide credit cycle."),
    ("bp_m", "Rate shock on AFS + FVTPL - Moderate", 0.01, PCT, "%", "100 bp rise in yields."),
    ("bp_s", "Rate shock on AFS + FVTPL - Severe", 0.02, PCT, "%", "200 bp rise in yields, applied together with the severe credit shock (combined scenario)."),
    ("rwa", "RWA held constant under stress", "Yes", None, "", "Simplification. In reality provisioned NPAs reduce RWA slightly, so holding RWA constant is conservative."),
    ("ppop", "Pre-provision profit used to absorb losses", "No", None, "", "Conservative: the stress assumes losses hit capital immediately, ignoring the Rs 70,401 crore of FY2026 core operating profit."),
    ("cont", "Contingency provision used to absorb losses", "No", None, "", "Conservative: the Rs 13,100 crore contingency provision is shown only as a memo item."),
    ("sec", "REGULATORY MINIMUMS (from AR p.172 / RBI)", None, None, None, None),
    ("min_cet1", "Minimum CET1 ratio (incl. CCB and D-SIB buffer)", 0.082, PCT, "%", "AR p.172: 8.20% = 5.5% CET1 + 2.5% capital conservation buffer + 0.2% D-SIB surcharge."),
    ("min_t1", "Minimum Tier-1 ratio", 0.097, PCT, "%", "AR p.172."),
    ("min_crar", "Minimum total CRAR", 0.117, PCT, "%", "AR p.172."),
    ("min_lcr", "Minimum LCR", 1.00, PCT1, "%", "RBI requirement, AR p.172."),
    ("lim1", "RBI tolerance - next day bucket", 0.05, PCT1, "%", "S12: net cumulative negative mismatch must not exceed 5% of cumulative outflows."),
    ("lim2", "RBI tolerance - 2 to 7 days", 0.10, PCT1, "%", "S12: 10%."),
    ("lim3", "RBI tolerance - 8 to 14 days", 0.15, PCT1, "%", "S12: 15%."),
    ("lim4", "RBI tolerance - 15 to 28/30 days", 0.20, PCT1, "%", "S12: 20% for 15-28 days. The bank discloses a 15-30 day bucket; the limit is applied to that bucket (approximation)."),
    ("sec", "DASHBOARD THRESHOLDS (analyst-set unless marked RBI)", None, None, None, None),
    ("t_gnpa_g", "GNPA ratio - Green if at or below", 0.02, PCT, "%", "Analyst threshold. Large private banks currently report 1.2%-1.5% (Peers sheet); 2% leaves room for normal cycles."),
    ("t_gnpa_a", "GNPA ratio - Amber if at or below", 0.03, PCT, "%", "Analyst threshold; above 3% would be roughly double the peer level."),
    ("t_nnpa_g", "Net NPA ratio - Green if at or below", 0.01, PCT, "%", "Analyst threshold."),
    ("t_nnpa_a", "Net NPA ratio - Amber if at or below", 0.02, PCT, "%", "Analyst threshold. (RBI Prompt Corrective Action risk threshold 1 starts at 6%.)"),
    ("t_pcr_g", "PCR - Green if at or above", 0.70, PCT1, "%", "RBI asked banks to reach 70% PCR in 2009-10; still used by the market as a benchmark."),
    ("t_pcr_a", "PCR - Amber if at or above", 0.60, PCT1, "%", "Analyst threshold."),
    ("t_slip_g", "Gross slippage ratio - Green if at or below", 0.02, PCT, "%", "Analyst threshold."),
    ("t_slip_a", "Gross slippage ratio - Amber if at or below", 0.03, PCT, "%", "Analyst threshold."),
    ("t_conc_g", "Top-20 borrower exposure - Green if at or below", 0.10, PCT1, "%", "Analyst threshold."),
    ("t_conc_a", "Top-20 borrower exposure - Amber if at or below", 0.15, PCT1, "%", "Analyst threshold."),
    ("t_buf", "Management buffer over regulatory capital minimum", 0.02, PCT, "%", "Green requires 2 pp above the regulatory minimum; Amber = between minimum and minimum + buffer; Red = below minimum."),
    ("t_lev_g", "Leverage ratio - Green if at or above", 0.05, PCT, "%", "RBI minimum leverage ratio for D-SIBs is 4%; Green needs 1 pp headroom."),
    ("t_lev_a", "Leverage ratio - Amber if at or above", 0.04, PCT, "%", "RBI minimum for D-SIBs."),
    ("t_lcr_g", "LCR - Green if at or above", 1.10, PCT1, "%", "10 pp above the 100% RBI minimum."),
    ("t_ldr_g", "Loan-to-deposit ratio - Green if at or below", 0.90, PCT1, "%", "Analyst threshold: lending funded comfortably by deposits."),
    ("t_ldr_a", "Loan-to-deposit ratio - Amber if at or below", 1.00, PCT1, "%", "Above 100% means lending exceeds deposits."),
    ("t_gap_g", "Liquidity gap - Green if worst utilisation of RBI limit at or below", 0.50, PCT1, "%", "Analyst threshold: using no more than half of any RBI tolerance limit."),
    ("t_gap_a", "Liquidity gap - Amber if worst utilisation at or below", 1.00, PCT1, "%", "Above 100% = breach of the RBI limit."),
    ("t_ear_g", "Earnings-at-risk (abs, % of NII) - Green if at or below", 0.05, PCT1, "%", "Analyst threshold."),
    ("t_ear_a", "Earnings-at-risk (abs, % of NII) - Amber if at or below", 0.10, PCT1, "%", "Analyst threshold."),
    ("t_var_g", "1-day 99% VaR (% of position) - Green if at or below", 0.03, PCT1, "%", "Analyst threshold for a single large-cap stock."),
    ("t_var_a", "1-day 99% VaR (% of position) - Amber if at or below", 0.05, PCT1, "%", "Analyst threshold."),
    ("t_bt_g", "Backtest exceptions (250 days) - Green if at or below", 4, NUM, "count", "Basel traffic-light approach: 0-4 exceptions = green zone."),
    ("t_bt_a", "Backtest exceptions - Amber (Basel yellow) if at or below", 9, NUM, "count", "Basel: 5-9 = yellow zone; 10 or more = red zone."),
]
r = 5
n = 0
for key, lab, val, fmt, unit, why in assumptions:
    if key == "sec":
        put(asm, f"B{r}", lab, bold=True)
        r += 1
        continue
    n += 1
    put(asm, f"A{r}", f"A{n}")
    put(asm, f"B{r}", lab, wrap=True)
    put(asm, f"C{r}", val, "in", fmt)
    put(asm, f"D{r}", unit)
    put(asm, f"E{r}", why, wrap=True)
    A[key] = f"Assumptions!$C${r}"
    AID[key] = f"A{n}"
    r += 1

# ======================================================================
# 4. INPUTS (Rs crore, FY2022-FY2026)
# ======================================================================
inp = sheet("Inputs", {"A": 52, "B": 9, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 9, "I": 70})
title(inp, "Inputs - five-year standalone financials (as published)", "Rs crore unless stated. Fiscal year ends 31 March. Blue = copied from source; black = arithmetic inside this sheet.")
header(inp, 4, ["Particulars", "Unit"] + YRS + ["Source", "Note"])
IN = {}
na = "n.a."
rows = [
    ("h", "BALANCE SHEET"),
    ("deposits", "Deposits", "Rs cr", [1064572, 1180841, 1412825, 1610348, 1794625], NUM, "S1,S4-S6", "Period-end."),
    ("advances", "Advances (net)", "Rs cr", [859020, 1019638, 1184406, 1341766, 1553893], NUM, "S1,S4-S6", "Net of provisions."),
    ("adv_prev", "Advances (net) - previous year-end", "Rs cr", ["=733729", "=C{advances}", "=D{advances}", "=E{advances}", "=F{advances}"], NUM, "S3", "FY2021 = Rs 7,337.29 bn from AR ten-year table (p.135); later years link to the row above."),
    ("investments", "Investments", "Rs cr", [310241, 362330, 461942, 504757, 492217], NUM, "S1,S4-S6", ""),
    ("cash", "Cash and balances with RBI", "Rs cr", [109523, 68526, 89712, 119928, 121024], NUM, "S1,S4-S6", ""),
    ("bank_bal", "Balances with banks and money at call", "Rs cr", [58300, 50912, 50214, 65634, 109311], NUM, "S1,S4-S6", ""),
    ("borrowings", "Borrowings (incl. subordinated debt)", "Rs cr", [107231, 119325, 124968, 123538, 124994], NUM, "S1,S4-S6", ""),
    ("total_assets", "Total assets", "Rs cr", [1411298, 1584207, 1871515, 2118240, 2372531], NUM, "S1,S4-S6", ""),
    ("eq_cap", "Equity share capital", "Rs cr", [1390, 1397, 1405, 1425, 1432], NUM, "S1,S4-S6", ""),
    ("esop", "Employee stock options outstanding", "Rs cr", [266, 761, 1405, 2070, 2682], NUM, "S1,S4-S6", ""),
    ("reserves", "Reserves and surplus", "Rs cr", [168856, 198558, 235589, 288582, 333257], NUM, "S1,S4-S6", ""),
    ("net_worth", "Net worth (capital + ESOP + reserves)", "Rs cr", ["=SUM(C{eq_cap}:C{reserves})", "=SUM(D{eq_cap}:D{reserves})", "=SUM(E{eq_cap}:E{reserves})", "=SUM(F{eq_cap}:F{reserves})", "=SUM(G{eq_cap}:G{reserves})"], NUM, "calc", "Matches the AR definition of 'Equity capital & reserves' (checked in Reconciliation)."),
    ("h", "PROFIT AND LOSS"),
    ("nii", "Net interest income", "Rs cr", [47466, 62129, 74306, 81165, 88075], NUM, "S1,S4-S6", ""),
    ("non_ii", "Non-interest income (excluding treasury)", "Rs cr", [17614, 19883, 22949, 26603, 29560], NUM, "S1,S4-S6", "Fees + dividend from subsidiaries + other."),
    ("opex", "Operating expenses", "Rs cr", [26733, 32873, 39133, 42372, 47234], NUM, "S1,S4-S6", ""),
    ("cop", "Core operating profit (reported)", "Rs cr", [38347, 49139, 58122, 65396, 70401], NUM, "S1,S4-S6", "Recomputed as NII + non-interest income - opex in Reconciliation."),
    ("prov", "Provisions (excluding tax)", "Rs cr", [8641, 6666, 3643, 4683, 5380], NUM, "S1,S4-S6", "FY2022-23 include contingency provisions."),
    ("treasury", "Treasury income / (loss)", "Rs cr", [903, -52, 9, 1903, 1198], NUM, "S1,S4-S6", ""),
    ("pbt", "Profit before tax (reported)", "Rs cr", [30609, 42421, 54488, 62616, 66219], NUM, "S1,S4-S6", ""),
    ("tax", "Provision for taxes", "Rs cr", [7270, 10525, 13600, 15389, 16072], NUM, "S1,S4-S6", ""),
    ("pat", "Profit after tax (reported)", "Rs cr", [23339, 31896, 40888, 47227, 50147], NUM, "S1,S4-S6", ""),
    ("h", "ASSET QUALITY (customer-assets basis = advances + credit substitutes)"),
    ("gnpa", "Gross NPAs (net of write-offs)", "Rs cr", [33920, 31184, 27962, 24166.18, 23051.93], NUM, "S3,S2", "FY2022-24 from AR highlights (Rs bn x 100); FY2025-26 from audited results."),
    ("nnpa_decl", "Memo: reported YoY decline in net NPAs in FY2023", "%", [None, 0.259, None, None, None], PCT1, "S6", "Used only to back out the FY2022 net NPA amount."),
    ("nnpa", "Net NPAs", "Rs cr", ["=D{nnpa}/(1-D{nnpa_decl})", 5155, 5377.79, 5589.41, 5459.46], NUM, "S6,S3,S2", "FY2022 DERIVED (Rs 5,155 cr / (1-25.9%)); FY2024 = opening FY2025 net NPAs on advances basis (AR p.199)."),
    ("gnpa_r", "Gross NPA ratio", "%", [0.0360, 0.0281, 0.0216, 0.0167, 0.0140], PCT, "S7,S6,S5,S4,S1", "FY2022 from S7 (secondary read) - flagged."),
    ("nnpa_r", "Net NPA ratio", "%", [0.0076, 0.0048, 0.0042, 0.0039, 0.0033], PCT, "S6,S5,S4,S1", ""),
    ("pcr", "Provision coverage ratio (reported)", "%", [na, 0.828, 0.803, 0.762, 0.758], PCT1, "S6,S5,S4,S1", "FY2022 PCR not captured in sources used."),
    ("contingency", "Contingency provision held", "Rs cr", [7450, 13100, 13100, 13100, 13100], NUM, "S6,S5,S4,S1", "FY2022 derived: Rs 13,100 cr held at FY2023 less Rs 5,650 cr created in FY2023 (S6)."),
    ("bb", "Performing corporate borrowers rated BB and below (fund + non-fund)", "Rs cr", [na, 4704, 5528, 2854, 3519], NUM, "S6,S5,S4,S1", "Watch-list of weaker performing borrowers."),
    ("restr", "Borrowers under resolution (fund-based, excl. NPAs)", "Rs cr", [na, 4508, 3059, 1956, 1496], NUM, "S6,S5,S4,S1", ""),
    ("rbi_agri", "RBI-directed additional standard asset provision (agri PSL book)", "Rs cr", [None, None, None, None, 1283], NUM, "S1", "RBI supervisory review found agri priority-sector loans not fully compliant with classification rules (Q3 FY2026)."),
    ("h", "CAPITAL (Basel III, after proposed dividend)"),
    ("crar", "Total capital adequacy ratio (CRAR)", "%", [0.1916, 0.1834, 0.1633, 0.1655, 0.1718], PCT, "S3", "AR p.4 highlights; FY2026 also in S1, S2."),
    ("tier1", "Tier-1 ratio", "%", [0.1835, 0.1760, 0.1560, 0.1594, 0.1635], PCT, "S3", "AR p.4 highlights."),
    ("cet1", "CET1 ratio", "%", [na, 0.1712, 0.1560, 0.1594, 0.1635], PCT, "S3,S5,S4,S1", "FY2022 CET1 not separately captured (bank then had AT1 bonds, so Tier-1 > CET1)."),
    ("h", "PROFITABILITY AND FUNDING"),
    ("nim", "Net interest margin", "%", [0.0396, 0.0448, 0.0453, 0.0432, 0.0432], PCT, "S3", "AR p.135."),
    ("roe", "Return on average equity", "%", [0.148, 0.173, 0.187, 0.180, 0.160], PCT1, "S3", "AR p.135."),
    ("casa", "Average CASA ratio (Q4 average)", "%", [na, 0.436, 0.389, 0.384, 0.386], PCT1, "S6,S5,S4,S1", "Quarterly average for Q4 of each year (press releases). Not available for FY2022 in sources used."),
]
r = 5
pending = []
for item in rows:
    if item[0] == "h":
        put(inp, f"A{r}", item[1], bold=True)
        r += 1
        continue
    key, lab, unit, vals, fmt, src, note = item
    IN[key] = r
    pending.append((r, vals, fmt))
    put(inp, f"A{r}", lab); put(inp, f"B{r}", unit); put(inp, f"H{r}", src); put(inp, f"I{r}", note, wrap=False)
    r += 1
for r_, vals, fmt in pending:
    for col, v in zip(YC, vals):
        if v is None:
            continue
        if isinstance(v, str) and v.startswith("="):
            f = v.format(**IN)
            kind = "in" if f == "=733729" else "ca"
            if f == "=733729":
                f = 733729
            put(inp, f"{col}{r_}", f, kind, fmt)
        elif v == na:
            put(inp, f"{col}{r_}", na).alignment = Alignment(horizontal="right")
        else:
            put(inp, f"{col}{r_}", v, "in", fmt)


def I(key, col):
    return f"Inputs!${col}${IN[key]}"


# ======================================================================
# 5. AR_NOTES (Rs million, FY2025 & FY2026)
# ======================================================================
ar = sheet("AR_Notes", {"A": 58, "B": 9, "C": 15, "D": 15, "E": 15, "F": 15, "G": 15, "H": 40})
title(ar, "Annual Report 2025-26 - detailed notes (standalone)", "Rs million exactly as printed in the Annual Report (source S3). Divide by 10 for Rs crore.")
N = {}
header(ar, 4, ["Particulars", "Unit", "FY2025", "FY2026", "", "", "", "AR page"])
ar_rows = [
    ("h", "CAPITAL ADEQUACY (Schedule 18, note 3)"),
    ("cet1_cap", "Common Equity Tier 1 capital", "Rs mn", 2567375.0, 2978177.6, "172"),
    ("at1_cap", "Additional Tier 1 capital", "Rs mn", 0, 0, "172"),
    ("t2_cap", "Tier 2 capital", "Rs mn", 99245.9, 152155.2, "172"),
    ("tot_cap", "Total capital", "Rs mn", 2666620.9, 3130332.8, "172"),
    ("rwa", "Total risk-weighted assets", "Rs mn", 16111044.0, 18217250.9, "172"),
    ("cet1_r", "CET1 ratio (reported)", "%", 0.1594, 0.1635, "172"),
    ("crar_r", "Total CRAR (reported)", "%", 0.1655, 0.1718, "172"),
    ("lev", "Leverage ratio (reported)", "%", 0.1026, 0.1074, "172"),
    ("h", "GROSS ADVANCES AND NPA MOVEMENT - advances basis (note 18)"),
    ("gnpa_open", "Gross NPAs - opening", "Rs mn", 273138.7, 235231.0, "198-199"),
    ("gnpa_add", "Add: additions during the year (gross slippage)", "Rs mn", 202011.3, 191312.0, "198-199"),
    ("gnpa_red", "Less: reductions during the year", "Rs mn", 239919.0, 200757.4, "198-199"),
    ("red_upg", "   of which upgradation", "Rs mn", 57314.7, 49263.5, "198-199"),
    ("red_rec", "   of which recoveries", "Rs mn", 80654.9, 65705.6, "198-199"),
    ("red_two", "   of which technical / prudential write-offs", "Rs mn", 82975.0, 74404.3, "198-199"),
    ("red_wo", "   of which other write-offs", "Rs mn", 18974.4, 11384.0, "198-199"),
    ("gnpa_close", "Gross NPAs - closing (reported)", "Rs mn", 235231.0, 225785.6, "198-199"),
    ("std_open", "Standard advances - opening", "Rs mn", 11791734.4, 13362667.9, "198-199"),
    ("gadv_close", "Gross advances (standard + NPA) - closing", "Rs mn", 13597898.9, 15710767.9, "198-199"),
    ("nnpa_open", "Net NPAs - opening", "Rs mn", 53777.9, 55894.1, "198-199"),
    ("nnpa_close", "Net NPAs - closing", "Rs mn", 55894.1, 54594.6, "198-199"),
    ("npa_prov", "Specific provisions held on NPAs - closing", "Rs mn", 179335.0, 171189.1, "198-199"),
    ("h", "MD&A ASSET QUALITY (customer-assets basis, Rs billion)"),
    ("mda_net_add", "Net additions to NPAs (gross additions less recoveries/upgrades)", "Rs bn", 84.48, 76.55, "129"),
    ("mda_rec", "Recoveries and upgrades", "Rs bn", 117.63, 114.92, "129"),
    ("mda_wo", "Write-offs", "Rs bn", 92.70, 84.24, "129"),
    ("mda_sold", "NPAs sold", "Rs bn", 29.74, 3.45, "129"),
    ("mda_gnpa", "Gross NPAs (customer assets) - closing", "Rs bn", 241.66, 230.52, "129"),
    ("retail_gnpa", "Retail gross NPA ratio", "%", 0.0116, 0.0088, "129"),
    ("h", "CONCENTRATION (note 21 / MD&A)"),
    ("top20_bor", "Exposure to 20 largest borrowers (% of total exposure)", "%", 0.0917, 0.0826, "210"),
    ("top20_nb", "Exposure to top 20 non-bank borrowers (% of total exposure)", "%", 0.075, 0.064, "128"),
    ("top10_grp", "Exposure to top 10 borrower groups (% of total exposure)", "%", 0.096, 0.103, "128"),
    ("top20_npa", "Top 20 NPA accounts (% of gross NPAs)", "%", 0.258, 0.247, "210"),
    ("top20_dep", "Top 20 depositors (% of total deposits)", "%", 0.0416, 0.0360, "174"),
    ("h", "INVESTMENTS BY CATEGORY - FY2026 (note 10.1, carrying value)"),
    ("inv_htm", "Held to maturity (HTM)", "Rs mn", None, 3279132.3, "183"),
    ("inv_afs", "Available for sale (AFS)", "Rs mn", None, 781868.7, "183"),
    ("inv_hft", "FVTPL - held for trading", "Rs mn", None, 599292.9, "183"),
    ("inv_fvo", "FVTPL - non-HFT", "Rs mn", None, 33226.1, "183"),
    ("inv_sub", "Subsidiaries, associates and JVs (at cost)", "Rs mn", None, 228653.3, "183"),
]
r = 5
for item in ar_rows:
    if item[0] == "h":
        put(ar, f"A{r}", item[1], bold=True); r += 1; continue
    key, lab, unit, v25, v26, pg = item
    N[key] = r
    fmt = PCT if unit == "%" else (NUM2 if unit == "Rs bn" else NUM1)
    put(ar, f"A{r}", lab); put(ar, f"B{r}", unit)
    if v25 is not None:
        put(ar, f"C{r}", v25, "in", fmt)
    put(ar, f"D{r}", v26, "in", fmt)
    put(ar, f"H{r}", "AR p." + pg)
    r += 1

# LCR block (quarters)
r += 1
put(ar, f"A{r}", "LIQUIDITY COVERAGE RATIO - quarterly averages (note 4)", bold=True); r += 1
header(ar, r, ["Particulars", "Unit", "Q4 FY2025", "Q1 FY2026", "Q2 FY2026", "Q3 FY2026", "Q4 FY2026", "AR page"]); r += 1
LCRQ = ["Q4 FY2025", "Q1 FY2026", "Q2 FY2026", "Q3 FY2026", "Q4 FY2026"]
lcr_rows = [
    ("hqla", "Total HQLA (weighted, average)", "Rs mn", [4424810.6, 4696051.6, 4663076.6, 4741675.8, 4806128.3]),
    ("nco", "Total net cash outflows (weighted, average)", "Rs mn", [3508686.4, 3659868.8, 3684167.3, 3754615.2, 3825416.0]),
    ("lcr_rep", "LCR (reported)", "%", [1.2611, 1.2831, 1.2657, 1.2629, 1.2564]),
]
for key, lab, unit, vals in lcr_rows:
    N[key] = r
    put(ar, f"A{r}", lab); put(ar, f"B{r}", unit)
    for col, v in zip(["C", "D", "E", "F", "G"], vals):
        put(ar, f"{col}{r}", v, "in", PCT if unit == "%" else NUM1)
    put(ar, f"H{r}", "AR p.173-174")
    r += 1

# Maturity pattern FY2026
r += 1
put(ar, f"A{r}", "MATURITY PATTERN AT 31-MAR-2026 (note 6) - Rs million", bold=True); r += 1
header(ar, r, ["Maturity bucket", "", "Loans & advances", "Investments", "Deposits", "Borrowings", "", "AR page"]); r += 1
mat = [
    ("Day 1", 36307.2, 1099403.4, 330857.9, 347.1),
    ("2 to 7 days", 287265.1, 182515.8, 1251086.1, 21860.0),
    ("8 to 14 days", 226923.4, 140459.2, 408529.8, 11347.7),
    ("15 to 30 days", 510744.4, 260743.6, 410575.6, 64961.7),
    ("31 days to 2 months", 707121.6, 155952.2, 552415.9, 130518.7),
    ("2 to 3 months", 673728.6, 101407.8, 507484.6, 46642.8),
    ("3 to 6 months", 1149565.4, 186272.2, 872053.8, 139561.4),
    ("6 months to 1 year", 1838759.8, 225048.2, 1423661.7, 203233.4),
    ("1 to 3 years", 4720920.1, 530174.9, 1668295.7, 307985.3),
    ("3 to 5 years", 2760329.5, 864044.5, 5273357.0, 75088.9),
    ("Above 5 years", 2627264.4, 1166163.9, 5247931.7, 248394.2),
]
MAT0 = r
for b, l_, i_, d_, br in mat:
    put(ar, f"A{r}", b)
    for col, v in zip(["C", "D", "E", "F"], [l_, i_, d_, br]):
        put(ar, f"{col}{r}", v, "in", NUM1)
    put(ar, f"H{r}", "AR p.178")
    r += 1
MAT1 = r - 1
put(ar, f"A{r}", "Total (sum of buckets)", bold=True)
for col in "CDEF":
    put(ar, f"{col}{r}", f"=SUM({col}{MAT0}:{col}{MAT1})", "ca", NUM1, bold=True).border = B_TOP
N["mat_tot"] = r
r += 1
put(ar, f"A{r}", "Total as printed in AR")
for col, v in zip("CDEF", [15538929.5, 4912185.7, 17946249.8, 1249941.2]):
    put(ar, f"{col}{r}", v, "in", NUM1)
N["mat_print"] = r
r += 2

# Sector-wise advances
put(ar, f"A{r}", "SECTOR-WISE ADVANCES AND GROSS NPAs (note 21) - Rs million", bold=True); r += 1
header(ar, r, ["Sector", "", "FY2025 advances", "FY2025 GNPA", "FY2026 advances", "FY2026 GNPA", "", "AR page"]); r += 1
sectors = [
    ("Priority - Agriculture and allied", 964623.8, 43656.6, 1032303.3, 47758.9),
    ("Priority - Industry", 1360189.9, 9892.1, 1617233.5, 11389.8),
    ("Priority - Services", 1962132.1, 20721.6, 2633076.0, 28320.8),
    ("Priority - Personal loans", 395096.7, 7667.2, 419817.5, 5939.2),
    ("Non-priority - Industry", 1710365.9, 67245.3, 1874223.7, 62630.2),
    ("Non-priority - Services", 2163445.3, 22686.2, 2375893.0, 17088.4),
    ("Non-priority - Personal loans", 5042045.2, 63362.0, 5758220.9, 52658.2),
]
SEC0 = r
for s, a1, g1, a2, g2 in sectors:
    put(ar, f"A{r}", s)
    for col, v in zip("CDEF", [a1, g1, a2, g2]):
        put(ar, f"{col}{r}", v, "in", NUM1)
    put(ar, f"H{r}", "AR p.211-212")
    r += 1
SEC1 = r - 1
put(ar, f"A{r}", "Total (sum of sectors)", bold=True)
for col in "CDEF":
    put(ar, f"{col}{r}", f"=SUM({col}{SEC0}:{col}{SEC1})", "ca", NUM1, bold=True).border = B_TOP
N["sec_tot"] = r
r += 1
put(ar, f"A{r}", "Total as printed in AR")
for col, v in zip("CDEF", [13597898.9, 235231.0, 15710767.9, 225785.6]):
    put(ar, f"{col}{r}", v, "in", NUM1)
N["sec_print"] = r
r += 1
put(ar, f"A{r}", "Memo sub-sectors (included above)", bold=True); r += 1
SUB0 = r
for s, a1, g1, a2, g2 in [
    ("   Infrastructure (non-priority industry)", 416216.3, 12351.9, 369574.1, 9715.7),
    ("   Commercial real estate (non-priority services)", 850853.6, 11712.1, 1065183.2, 8084.7),
    ("   Housing (non-priority personal)", 2024202.2, 17870.4, 2308171.2, 15828.3),
]:
    put(ar, f"A{r}", s)
    for col, v in zip("CDEF", [a1, g1, a2, g2]):
        put(ar, f"{col}{r}", v, "in", NUM1)
    put(ar, f"H{r}", "AR p.211-212")
    r += 1
SUB1 = r - 1


def NR(key, col="D"):
    return f"AR_Notes!${col}${N[key]}"


# ======================================================================
# 6. CREDIT RISK
# ======================================================================
cr = sheet("Credit_Risk", {"A": 58, "B": 9, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 13, "I": 13, "J": 50})
title(cr, "Credit risk", "Rs crore unless stated. Green = linked from Inputs / AR_Notes; black = calculated here.")
CR = {}
put(cr, "A4", "A. Asset-quality trend", bold=True)
header(cr, 5, ["Metric", "Unit"] + YRS + ["", "", "How calculated"])
r = 6
trend = [
    ("gnpa", "Gross NPAs", "Rs cr", lambda c: f"={I('gnpa', c)}", NUM, "lk", "Inputs"),
    ("nnpa", "Net NPAs", "Rs cr", lambda c: f"={I('nnpa', c)}", NUM, "lk", "Inputs"),
    ("gnpa_r", "Gross NPA ratio", "%", lambda c: f"={I('gnpa_r', c)}", PCT, "lk", "Inputs (reported)"),
    ("nnpa_r", "Net NPA ratio", "%", lambda c: f"={I('nnpa_r', c)}", PCT, "lk", "Inputs (reported)"),
    ("gnpa_yoy", "Change in gross NPAs (YoY)", "%", lambda c: None if c == "C" else f"={c}{{gnpa}}/{chr(ord(c)-1)}{{gnpa}}-1", PCT1, "ca", "GNPA / prior-year GNPA - 1"),
    ("pcr_rep", "Provision coverage ratio (reported)", "%", lambda c: f"={I('pcr', c)}", PCT1, "lk", "Inputs (reported)"),
    ("pcr_calc", "Provision coverage ratio (recomputed, advances basis)", "%", None, PCT1, "ca", "1 - net NPAs / gross NPAs (AR_Notes, advances basis)"),
    ("avg_adv", "Average net advances", "Rs cr", lambda c: f"=({I('advances', c)}+{I('adv_prev', c)})/2", NUM, "lk", "(Opening + closing) / 2"),
    ("ccost", "Credit cost (provisions / average advances)", "%", lambda c: f"={I('prov', c)}/{c}{{avg_adv}}", PCT, "ca", "Total provisions incl. contingency / average net advances"),
    ("cont_pct", "Contingency provision (% of net advances)", "%", lambda c: f"={I('contingency', c)}/{I('advances', c)}", PCT, "ca", "Buffer not yet allocated to specific loans"),
    ("bb_pct", "BB-and-below book (% of net advances)", "%", lambda c: None if c == "C" else f"={I('bb', c)}/{I('advances', c)}", PCT, "ca", "Watch-list / net advances (fund + non-fund numerator: indicative)"),
    ("restr_pct", "Under resolution (% of net advances)", "%", lambda c: None if c == "C" else f"={I('restr', c)}/{I('advances', c)}", PCT, "ca", "Restructured standard book / net advances"),
]
for key, *_ in trend:
    CR[key] = r
    r += 1
for key, lab, unit, fn, fmt, kind, how in trend:
    rr = CR[key]
    put(cr, f"A{rr}", lab); put(cr, f"B{rr}", unit); put(cr, f"J{rr}", how)
    if key == "pcr_calc":
        put(cr, f"C{rr}", na).alignment = Alignment(horizontal="right")
        put(cr, f"D{rr}", na).alignment = Alignment(horizontal="right")
        put(cr, f"E{rr}", f"=1-{NR('nnpa_open','C')}/{NR('gnpa_open','C')}", "lk", fmt)
        put(cr, f"F{rr}", f"=1-{NR('nnpa_close','C')}/{NR('gnpa_close','C')}", "lk", fmt)
        put(cr, f"G{rr}", f"=1-{NR('nnpa_close','D')}/{NR('gnpa_close','D')}", "lk", fmt)
        continue
    for c in YC:
        f = fn(c)
        if f is None:
            continue
        f = f.replace("{gnpa}", str(CR["gnpa"])).replace("{avg_adv}", str(CR["avg_adv"]))
        put(cr, f"{c}{rr}", f, kind, fmt)

r += 1
put(cr, f"A{r}", "B. NPA movement and slippage (advances basis, Rs million)", bold=True); r += 1
header(cr, r, ["Metric", "Unit", "FY2025", "FY2026", "", "", "", "", "", "How calculated"]); r += 1
mv = [
    ("open", "Opening gross NPAs", "Rs mn", "={a}", "gnpa_open", NUM1, "lk", "AR_Notes"),
    ("add", "Add: additions (gross slippage)", "Rs mn", "={a}", "gnpa_add", NUM1, "lk", "AR_Notes"),
    ("upg", "Less: upgradations", "Rs mn", "=-{a}", "red_upg", NUM1, "lk", "AR_Notes"),
    ("rec", "Less: recoveries", "Rs mn", "=-{a}", "red_rec", NUM1, "lk", "AR_Notes"),
    ("two", "Less: technical / prudential write-offs", "Rs mn", "=-{a}", "red_two", NUM1, "lk", "AR_Notes"),
    ("wo", "Less: other write-offs", "Rs mn", "=-{a}", "red_wo", NUM1, "lk", "AR_Notes"),
    ("close", "Closing gross NPAs (rolled forward)", "Rs mn", "=SUM({c}{open}:{c}{wo})", None, NUM1, "ca", "Opening + additions - reductions"),
    ("rep", "Closing gross NPAs (reported)", "Rs mn", "={a}", "gnpa_close", NUM1, "lk", "AR_Notes"),
    ("diff", "Difference (should be zero)", "Rs mn", "={c}{close}-{c}{rep}", None, NUM1, "ca", "Roll-forward check"),
    ("slip", "Gross slippage ratio", "%", "={c}{add}/{a}", "std_open", PCT, "ca", "Additions / opening standard advances"),
    ("netadd", "Net additions (additions - upgrades - recoveries)", "Rs mn", "={c}{add}+{c}{upg}+{c}{rec}", None, NUM1, "ca", "Fresh NPAs not cured during the year"),
    ("netslip", "Net slippage ratio", "%", "={c}{netadd}/{a}", "std_open", PCT, "ca", "Net additions / opening standard advances"),
    ("cure", "Recovery + upgrade rate", "%", "=-({c}{upg}+{c}{rec})/{c}{open}", None, PCT1, "ca", "Share of opening NPAs cured or recovered"),
    ("wrate", "Write-off rate", "%", "=-({c}{two}+{c}{wo})/{c}{open}", None, PCT1, "ca", "Share of opening NPAs written off"),
    ("gnpa_adv", "Gross NPA ratio (advances basis)", "%", "={c}{rep}/{a}", "gadv_close", PCT, "ca", "Closing GNPA / gross advances"),
]
MV = {}
for key, *_ in mv:
    MV[key] = r
    r += 1
for key, lab, unit, f, akey, fmt, kind, how in mv:
    rr = MV[key]
    put(cr, f"A{rr}", lab); put(cr, f"B{rr}", unit); put(cr, f"J{rr}", how)
    for c, arc in (("C", "C"), ("D", "D")):
        ff = f
        if akey:
            ff = ff.replace("{a}", NR(akey, arc))
        ff = ff.replace("{c}", c)
        for k, v in MV.items():
            ff = ff.replace("{" + k + "}", str(v))
        put(cr, f"{c}{rr}", ff, kind, fmt)
CR.update({"mv_" + k: v for k, v in MV.items()})

r += 1
put(cr, f"A{r}", "C. Sector-wise gross NPAs (advances basis)", bold=True); r += 1
header(cr, r, ["Sector", "", "FY2025 GNPA %", "FY2026 GNPA %", "Change (bps)", "Share of FY26 advances", "Share of FY26 GNPA", "", "", "Reading"]); r += 1
SC0 = r
for k in range(SEC0, SEC1 + 1):
    put(cr, f"A{r}", f"=AR_Notes!A{k}", "lk")
    put(cr, f"C{r}", f"=AR_Notes!D{k}/AR_Notes!C{k}", "lk", PCT)
    put(cr, f"D{r}", f"=AR_Notes!F{k}/AR_Notes!E{k}", "lk", PCT)
    put(cr, f"E{r}", f"=(D{r}-C{r})*10000", "ca", NUM)
    put(cr, f"F{r}", f"=AR_Notes!E{k}/AR_Notes!$E${N['sec_tot']}", "lk", PCT1)
    put(cr, f"G{r}", f"=AR_Notes!F{k}/AR_Notes!$F${N['sec_tot']}", "lk", PCT1)
    r += 1
put(cr, f"A{r}", "Total", bold=True)
put(cr, f"C{r}", f"=AR_Notes!D{N['sec_tot']}/AR_Notes!C{N['sec_tot']}", "lk", PCT)
put(cr, f"D{r}", f"=AR_Notes!F{N['sec_tot']}/AR_Notes!E{N['sec_tot']}", "lk", PCT)
put(cr, f"E{r}", f"=(D{r}-C{r})*10000", "ca", NUM)
put(cr, f"F{r}", f"=SUM(F{SC0}:F{r-1})", "ca", PCT1)
put(cr, f"G{r}", f"=SUM(G{SC0}:G{r-1})", "ca", PCT1)
r += 1
for k in range(SUB0, SUB1 + 1):
    put(cr, f"A{r}", f"=AR_Notes!A{k}", "lk")
    put(cr, f"C{r}", f"=AR_Notes!D{k}/AR_Notes!C{k}", "lk", PCT)
    put(cr, f"D{r}", f"=AR_Notes!F{k}/AR_Notes!E{k}", "lk", PCT)
    put(cr, f"E{r}", f"=(D{r}-C{r})*10000", "ca", NUM)
    put(cr, f"F{r}", f"=AR_Notes!E{k}/AR_Notes!$E${N['sec_tot']}", "lk", PCT1)
    put(cr, f"G{r}", f"=AR_Notes!F{k}/AR_Notes!$F${N['sec_tot']}", "lk", PCT1)
    r += 1
put(cr, f"J{SC0}", "Highest sector GNPA ratio is priority-sector agriculture.", "i")

r += 1
put(cr, f"A{r}", "D. Concentration", bold=True); r += 1
header(cr, r, ["Metric", "Unit", "FY2025", "FY2026", "Change (bps)", "", "", "", "", "Reading"]); r += 1
for key, lab in [("top20_bor", "Top 20 borrowers (% of total exposure)"), ("top20_nb", "Top 20 non-bank borrowers (% of total exposure)"),
                 ("top10_grp", "Top 10 borrower groups (% of total exposure)"), ("top20_npa", "Top 20 NPA accounts (% of gross NPAs)"),
                 ("retail_gnpa", "Retail gross NPA ratio")]:
    CR["c_" + key] = r
    put(cr, f"A{r}", lab); put(cr, f"B{r}", "%")
    put(cr, f"C{r}", f"={NR(key,'C')}", "lk", PCT)
    put(cr, f"D{r}", f"={NR(key,'D')}", "lk", PCT)
    put(cr, f"E{r}", f"=(D{r}-C{r})*10000", "ca", NUM)
    r += 1
put(cr, f"J{CR['c_top10_grp']}", "Group-level concentration rose while single-name fell.", "i")

# ======================================================================
# 7. LIQUIDITY RISK
# ======================================================================
lq = sheet("Liquidity_Risk", {"A": 34, "B": 13, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 13, "I": 14, "J": 14, "K": 13, "L": 11, "M": 12})
title(lq, "Liquidity risk", "Rs crore unless stated.")
LQ = {}
put(lq, "A4", "A. Liquidity coverage ratio (quarterly average)", bold=True)
header(lq, 5, ["Metric", "Q4 FY2025", "Q1 FY2026", "Q2 FY2026", "Q3 FY2026", "Q4 FY2026"])
qc = ["C", "D", "E", "F", "G"]
lc = ["B", "C", "D", "E", "F"]
r = 6
for key, lab, fmtx, mk in [
    ("hqla", "HQLA (Rs crore)", NUM, lambda a: f"={a}/10"),
    ("nco", "Net cash outflows (Rs crore)", NUM, lambda a: f"={a}/10"),
]:
    LQ[key] = r
    put(lq, f"A{r}", lab)
    for c_, a_ in zip(lc, qc):
        put(lq, f"{c_}{r}", mk(f"AR_Notes!${a_}${N[key]}"), "lk", fmtx)
    r += 1
LQ["lcr"] = r
put(lq, f"A{r}", "LCR (recomputed)")
for c_ in lc:
    put(lq, f"{c_}{r}", f"={c_}{LQ['hqla']}/{c_}{LQ['nco']}", "ca", PCT)
r += 1
LQ["lcr_rep"] = r
put(lq, f"A{r}", "LCR (reported)")
for c_, a_ in zip(lc, qc):
    put(lq, f"{c_}{r}", f"=AR_Notes!${a_}${N['lcr_rep']}", "lk", PCT)
r += 1
LQ["lcr_head"] = r
put(lq, f"A{r}", "Headroom over 100% minimum (pp)")
for c_ in lc:
    put(lq, f"{c_}{r}", f"=({c_}{LQ['lcr']}-{A['min_lcr']})*100", "lk", NUM1)
r += 1
LQ["hqla_surplus"] = r
put(lq, f"A{r}", "Surplus HQLA over 100% LCR (Rs crore)")
for c_ in lc:
    put(lq, f"{c_}{r}", f"={c_}{LQ['hqla']}-{c_}{LQ['nco']}*{A['min_lcr']}", "lk", NUM)
r += 2

put(lq, f"A{r}", "B. Funding profile", bold=True); r += 1
header(lq, r, ["Metric"] + YRS); r += 1
for key, lab, fmtx, fn in [
    ("ldr", "Loan-to-deposit ratio", PCT1, lambda y: f"={I('advances', y)}/{I('deposits', y)}"),
    ("dep_share", "Deposits as % of deposits + borrowings", PCT1, lambda y: f"={I('deposits', y)}/({I('deposits', y)}+{I('borrowings', y)})"),
    ("liq_assets", "Cash + bank balances (% of total assets)", PCT1, lambda y: f"=({I('cash', y)}+{I('bank_bal', y)})/{I('total_assets', y)}"),
    ("dep_g", "Deposit growth (YoY)", PCT1, None),
    ("adv_g", "Advances growth (YoY)", PCT1, None),
]:
    LQ[key] = r
    put(lq, f"A{r}", lab)
    for c_, y in zip(lc, YC):
        if fn:
            put(lq, f"{c_}{r}", fn(y), "lk", fmtx)
        elif y != "C":
            prev = chr(ord(y) - 1)
            src = "deposits" if key == "dep_g" else "advances"
            put(lq, f"{c_}{r}", f"={I(src, y)}/{I(src, prev)}-1", "lk", fmtx)
    r += 1
LQ["casa"] = r
put(lq, f"A{r}", "Average CASA ratio (Q4)")
for c_, y in zip(lc, YC):
    put(lq, f"{c_}{r}", f"={I('casa', y)}", "lk", PCT1)
r += 1
LQ["top20dep"] = r
put(lq, f"A{r}", "Top 20 depositors (% of deposits)")
put(lq, f"E{r}", f"={NR('top20_dep','C')}", "lk", PCT)
put(lq, f"F{r}", f"={NR('top20_dep','D')}", "lk", PCT)
r += 2

put(lq, f"A{r}", "C. Structural liquidity gap at 31-Mar-2026 (Rs crore, partial balance sheet)", bold=True); r += 1
put(lq, f"A{r}", "Inflows = loans + investments; outflows = deposits + borrowings (bank's own behavioural bucketing per RBI returns). Cash, other assets, equity and off-balance sheet items are excluded - see Assumptions/Guide.", "i"); r += 1
header(lq, r, ["Bucket", "Loans", "Investments", "Total inflows", "Deposits", "Borrowings", "Total outflows", "Gap", "Cumulative gap", "Cumulative outflows", "Cum. gap % of cum. outflows", "RBI limit", "Status"]); r += 1
G0 = r
lims = [A["lim1"], A["lim2"], A["lim3"], A["lim4"]]
for k in range(len(mat)):
    ar_r = MAT0 + k
    put(lq, f"A{r}", f"=AR_Notes!A{ar_r}", "lk")
    put(lq, f"B{r}", f"=AR_Notes!C{ar_r}/10", "lk", NUM)
    put(lq, f"C{r}", f"=AR_Notes!D{ar_r}/10", "lk", NUM)
    put(lq, f"D{r}", f"=B{r}+C{r}", "ca", NUM)
    put(lq, f"E{r}", f"=AR_Notes!E{ar_r}/10", "lk", NUM)
    put(lq, f"F{r}", f"=AR_Notes!F{ar_r}/10", "lk", NUM)
    put(lq, f"G{r}", f"=E{r}+F{r}", "ca", NUM)
    put(lq, f"H{r}", f"=D{r}-G{r}", "ca", NUM)
    put(lq, f"I{r}", f"=SUM($H${G0}:H{r})", "ca", NUM)
    put(lq, f"J{r}", f"=SUM($G${G0}:G{r})", "ca", NUM)
    put(lq, f"K{r}", f"=I{r}/J{r}", "ca", PCT1)
    if k < 4:
        put(lq, f"L{r}", f"=-{lims[k]}", "lk", PCT1)
        put(lq, f"M{r}", f'=IF(K{r}>=L{r},"Within","Breach")', "ca")
    r += 1
G1 = r - 1
put(lq, f"A{r}", "Total", bold=True)
for col in "BCDEFGH":
    put(lq, f"{col}{r}", f"=SUM({col}{G0}:{col}{G1})", "ca", NUM, bold=True).border = B_TOP
r += 1
LQ["gap_util"] = r
put(lq, f"A{r}", "Worst utilisation of RBI tolerance limit (first 30 days)")
put(lq, f"K{r}", "=MAX(" + ",".join([f"MAX(0,-K{G0+k})/-L{G0+k}" for k in range(4)]) + ")", "ca", PCT1)
put(lq, f"L{r}", "0% = no negative mismatch; 100% = at the limit", "i")
LQ["G0"] = G0

# ======================================================================
# 8. INTEREST RATE RISK
# ======================================================================
ir = sheet("Interest_Rate_Risk", {"A": 34, "B": 15, "C": 15, "D": 15, "E": 13, "F": 13, "G": 15, "H": 40})
title(ir, "Interest rate risk in the banking book", "Rs crore. Traditional repricing-gap method using the contractual maturity pattern (AR note 6).")
put(ir, "A4", "A. One-year repricing gap and earnings-at-risk (EaR)", bold=True)
put(ir, "A5", "Rate-sensitive assets (RSA) = loans + investments; rate-sensitive liabilities (RSL) = deposits + borrowings. Floating-rate loans actually reprice faster than their maturity, so true asset sensitivity is higher than shown.", "i")
header(ir, 6, ["Bucket", "RSA", "RSL", "Gap (RSA - RSL)", "Mid-point (years)", "Weight (1 - mid)", "Change in NII for shock", "Note"])
mids = [0.5 / 365, 4.5 / 365, 11 / 365, 22.5 / 365, 45 / 365, 75 / 365, 0.375, 0.75]
r = 7
IR0 = r
for k in range(8):
    ar_r = MAT0 + k
    put(ir, f"A{r}", f"=AR_Notes!A{ar_r}", "lk")
    put(ir, f"B{r}", f"=(AR_Notes!C{ar_r}+AR_Notes!D{ar_r})/10", "lk", NUM)
    put(ir, f"C{r}", f"=(AR_Notes!E{ar_r}+AR_Notes!F{ar_r})/10", "lk", NUM)
    put(ir, f"D{r}", f"=B{r}-C{r}", "ca", NUM)
    put(ir, f"E{r}", round(mids[k], 6), "in", DEC4)
    put(ir, f"F{r}", f"=1-E{r}", "ca", DEC4)
    put(ir, f"G{r}", f"=D{r}*{A['shock']}*F{r}", "lk", NUM)
    r += 1
IR1 = r - 1
put(ir, f"H{IR0}", "Mid-points: bucket mid-day / 365 (inputs).", "i")
put(ir, f"A{r}", "Total within one year", bold=True)
for col in "BCDG":
    put(ir, f"{col}{r}", f"=SUM({col}{IR0}:{col}{IR1})", "ca", NUM, bold=True).border = B_TOP
IRT = r
r += 2
IR = {}
for key, lab, f, fmt, kind in [
    ("gap_ratio", "One-year gap as % of total assets", f"=D{IRT}/{I('total_assets','G')}", PCT1, "lk"),
    ("rsa_rsl", "RSA / RSL (one year)", f"=B{IRT}/C{IRT}", NUM2, "ca"),
    ("ear_up", "EaR: +100 bp parallel shock (Rs crore)", f"=G{IRT}", NUM, "ca"),
    ("ear_dn", "EaR: -100 bp parallel shock (Rs crore)", f"=-G{IRT}", NUM, "ca"),
    ("nii", "FY2026 net interest income (Rs crore)", f"={I('nii','G')}", NUM, "lk"),
    ("ear_pct", "EaR (+100 bp) as % of NII", f"=G{IRT}/{I('nii','G')}", PCT, "lk"),
]:
    IR[key] = r
    put(ir, f"A{r}", lab); put(ir, f"B{r}", f, kind, fmt)
    r += 1
put(ir, f"C{IR['ear_up']}", "Positive gap -> NII rises when rates rise (asset-sensitive).", "i")
r += 1
put(ir, f"A{r}", "B. Mark-to-market sensitivity of fair-valued investments", bold=True); r += 1
for key, lab, f, fmt, kind in [
    ("fv_book", "AFS + FVTPL book (Rs crore)", f"=({NR('inv_afs')}+{NR('inv_hft')}+{NR('inv_fvo')})/10", NUM, "lk"),
    ("dur", "Assumed modified duration (years)", f"={A['dur']}", NUM1, "lk"),
    ("mtm100", "MTM loss for +100 bp (Rs crore)", None, NUM, "ca"),
    ("mtm200", "MTM loss for +200 bp (Rs crore)", None, NUM, "ca"),
    ("cet1", "CET1 capital (Rs crore)", f"={NR('cet1_cap')}/10", NUM, "lk"),
    ("mtm200_pct", "MTM loss (+200 bp) as % of CET1 capital", None, PCT, "ca"),
    ("htm", "Memo: HTM book not marked to market (Rs crore)", f"={NR('inv_htm')}/10", NUM, "lk"),
]:
    IR[key] = r
    put(ir, f"A{r}", lab)
    r += 1
put(ir, f"B{IR['fv_book']}", f"=({NR('inv_afs')}+{NR('inv_hft')}+{NR('inv_fvo')})/10", "lk", NUM)
put(ir, f"B{IR['dur']}", f"={A['dur']}", "lk", NUM1)
put(ir, f"B{IR['mtm100']}", f"=B{IR['fv_book']}*B{IR['dur']}*0.01", "ca", NUM)
put(ir, f"B{IR['mtm200']}", f"=B{IR['fv_book']}*B{IR['dur']}*0.02", "ca", NUM)
put(ir, f"B{IR['cet1']}", f"={NR('cet1_cap')}/10", "lk", NUM)
put(ir, f"B{IR['mtm200_pct']}", f"=B{IR['mtm200']}/B{IR['cet1']}", "ca", PCT)
put(ir, f"B{IR['htm']}", f"={NR('inv_htm')}/10", "lk", NUM)
put(ir, f"C{IR['mtm100']}", "Loss ~ value x modified duration x yield change (first-order approximation).", "i")

# ======================================================================
# 9. PRICE DATA
# ======================================================================
px = sheet("Price_Data", {"A": 12, "B": 14, "C": 13, "D": 14, "E": 13, "F": 22})
title(px, "Daily price data (source S13)", "Adjusted close in Rs / index points. Log return = LN(P_t / P_t-1).")
a = pd.read_csv(os.path.join(ROOT, "data", "ICICIBANK.NS.csv"), header=[0, 1], index_col=0, parse_dates=True)["Adj Close"].iloc[:, 0]
nf = pd.read_csv(os.path.join(ROOT, "data", "NSEI.csv"), header=[0, 1], index_col=0, parse_dates=True)["Adj Close"].iloc[:, 0]
df = pd.concat([a.rename("icici"), nf.rename("nifty")], axis=1).sort_index()
df = df[df["icici"].notna()]
filled = df.index[df["nifty"].isna()].tolist()
df["nifty"] = df["nifty"].ffill()
header(px, 4, ["Date", "ICICI Bank adj. close", "ICICI log return", "NIFTY 50 close", "NIFTY log return", "Validation flag"])
P0 = 5
for k, (dt, row) in enumerate(df.iterrows()):
    rr = P0 + k
    c = put(px, f"A{rr}", dt.to_pydatetime().date(), "in", "dd-mmm-yyyy")
    put(px, f"B{rr}", round(float(row["icici"]), 4), "in", NUM2)
    nc = put(px, f"D{rr}", round(float(row["nifty"]), 4), "in", NUM2)
    if dt in filled:
        nc.comment = Comment("NIFTY value missing in source for this date; previous close carried forward (data validation).", "Analyst")
    if k > 0:
        put(px, f"C{rr}", f"=LN(B{rr}/B{rr-1})", "ca", DEC4)
        put(px, f"E{rr}", f"=LN(D{rr}/D{rr-1})", "ca", DEC4)
        put(px, f"F{rr}", f'=IF(ABS(C{rr})>{A["big"]},"Large move - review","")', "lk")
P1 = P0 + len(df) - 1
R0 = P0 + 1                      # first return row
W1 = P1                          # last return row
W0 = P1 - 249                    # 250-return VaR window
BT0 = P1 - 249                   # backtest days (last 250)
assert BT0 - 250 >= R0, "not enough history for backtest"

# ======================================================================
# 10. MARKET RISK
# ======================================================================
mk = sheet("Market_Risk", {"A": 52, "B": 16, "C": 16, "D": 60})
title(mk, "Market risk - Value-at-Risk on an ICICI Bank share position", "Illustrates the VaR method the bank's risk teams use. The bank's own trading-book VaR is not publicly disclosed.")
win = f"Price_Data!$C${W0}:$C${W1}"
winN = f"Price_Data!$E${W0}:$E${W1}"
allr = f"Price_Data!$C${R0}:$C${W1}"
MK = {}
lines = [
    ("h", "A. Window and parameters"),
    ("from", "Window start date", f"=Price_Data!A{W0}", "dd-mmm-yyyy", "lk", ""),
    ("to", "Window end date", f"=Price_Data!A{W1}", "dd-mmm-yyyy", "lk", ""),
    ("n", "Number of daily returns in window", f"=COUNT({win})", NUM, "lk", "Should equal the look-back assumption (250)."),
    ("pos", "Position size (Rs)", f"={A['pos']}", NUM, "lk", ""),
    ("h", "B. Return statistics (window)"),
    ("mean", "Mean daily log return", f"=AVERAGE({win})", '0.000%', "lk", ""),
    ("sd", "Standard deviation of daily returns", f"=STDEV({win})", '0.000%', "lk", "Sample standard deviation."),
    ("vol", "Annualised volatility", f"=B{{sd}}*SQRT({A['tdays']})", PCT, "lk", "Daily sd x square root of 250."),
    ("min", "Worst daily return in window", f"=MIN({win})", PCT, "lk", ""),
    ("max", "Best daily return in window", f"=MAX({win})", PCT, "lk", ""),
    ("beta", "Beta vs NIFTY 50", f"=SLOPE({win},{winN})", NUM2, "lk", "Sensitivity of the stock to the market index."),
    ("corr", "Correlation with NIFTY 50", f"=CORREL({win},{winN})", NUM2, "lk", ""),
    ("h", "C. 1-day Value-at-Risk and Expected Shortfall"),
    ("hv99", "Historical VaR 99% (% of position)", f"=-PERCENTILE({win},1-{A['conf']})", PCT, "lk", "Loss exceeded on only 1% of days in the window."),
    ("hv95", "Historical VaR 95% (% of position)", f"=-PERCENTILE({win},1-{A['conf95']})", PCT, "lk", ""),
    ("pv99", "Parametric (normal) VaR 99% (% of position)", f"=NORMSINV({A['conf']})*B{{sd}}-B{{mean}}", PCT, "lk", "z x sd - mean; assumes normally distributed returns."),
    ("pv95", "Parametric (normal) VaR 95% (% of position)", f"=NORMSINV({A['conf95']})*B{{sd}}-B{{mean}}", PCT, "lk", ""),
    ("es", "Historical Expected Shortfall 97.5% (% of position)", f"=-AVERAGEIF({win},\"<=\"&PERCENTILE({win},1-{A['es_conf']}))", PCT, "lk", "Average loss on the worst 2.5% of days."),
    ("hv99_rs", "Historical VaR 99% (Rs)", "=B{hv99}*B{pos}", NUM, "ca", ""),
    ("pv99_rs", "Parametric VaR 99% (Rs)", "=B{pv99}*B{pos}", NUM, "ca", ""),
    ("es_rs", "Expected Shortfall 97.5% (Rs)", "=B{es}*B{pos}", NUM, "ca", ""),
    ("fat", "Parametric minus historical VaR 99% (pp)", "=(B{pv99}-B{hv99})*100", NUM2, "ca", "Positive = the normal model is more conservative than history here."),
    ("h", "D. 10-day VaR (square-root-of-time scaling)"),
    ("hv99_10", "Historical VaR 99%, 10-day (% of position)", f"=B{{hv99}}*SQRT({A['hold']})", PCT, "lk", ""),
    ("hv99_10rs", "Historical VaR 99%, 10-day (Rs)", "=B{hv99_10}*B{pos}", NUM, "ca", ""),
    ("h", "E. Stressed view (full sample since Nov-2023)"),
    ("worst", "Worst daily return in full sample", f"=MIN({allr})", PCT, "lk", ""),
    ("worst_d", "Date of worst daily return", f"=INDEX(Price_Data!$A${R0}:$A${W1},MATCH(B{{worst}},{allr},0))", "dd-mmm-yyyy", "lk", ""),
    ("worst_rs", "Loss on worst day (Rs, log-return approximation)", "=-B{worst}*B{pos}", NUM, "ca", "Compare with 1-day VaR: a single day can exceed VaR - that is why ES is reported."),
    ("h", "F. Data validation"),
    ("dv_px", "Price observations", f"=COUNT(Price_Data!$B${P0}:$B${P1})", NUM, "lk", ""),
    ("dv_ret", "Return observations", f"=COUNT({allr})", NUM, "lk", "Should equal prices - 1."),
    ("dv_blank", "Blank price cells", f"=COUNTBLANK(Price_Data!$B${P0}:$B${P1})", NUM, "lk", "Should be 0."),
    ("dv_dup", "Duplicate dates", f"=SUMPRODUCT((COUNTIF(Price_Data!$A${P0}:$A${P1},Price_Data!$A${P0}:$A${P1})>1)*1)", NUM, "lk", "Should be 0."),
    ("dv_order", "Dates out of order", f"=SUMPRODUCT((Price_Data!$A${P0+1}:$A${P1}<=Price_Data!$A${P0}:$A${P1-1})*1)", NUM, "lk", "Should be 0."),
    ("dv_big", "Returns flagged as large moves", f"=COUNTIF(Price_Data!$F${R0}:$F${W1},\"Large move - review\")", NUM, "lk", "Reviewed: no corporate action found; kept in data."),
    ("dv_fill", "NIFTY values carried forward (missing in source)", len(filled), NUM, "in", "15-Jan-2026: NIFTY close missing in source; previous close used (affects beta only)."),
]
r = 4
for item in lines:
    if item[0] == "h":
        r += 1 if r > 4 else 0
        put(mk, f"A{r}", item[1], bold=True); r += 1
        continue
    MK[item[0]] = r
    r += 1
for item in lines:
    if item[0] == "h":
        continue
    key, lab, f, fmt, kind, note = item
    rr = MK[key]
    if isinstance(f, str):
        for k_, v_ in MK.items():
            f = f.replace("{" + k_ + "}", str(v_))
    put(mk, f"A{rr}", lab); put(mk, f"B{rr}", f, kind, fmt); put(mk, f"D{rr}", note, "i")

# ======================================================================
# 11. BACKTEST
# ======================================================================
bt = sheet("Backtest", {"A": 14, "B": 14, "C": 16, "D": 12, "F": 46, "G": 16, "H": 50})
title(bt, "VaR backtest - last 250 trading days", "Each day's 99% historical VaR is estimated from the 250 returns BEFORE that day, then compared with the actual return.")
header(bt, 4, ["Date", "Actual return", "VaR 99% (prior 250 days)", "Exception (1 = loss > VaR)"])
B0 = 5
for k in range(250):
    rr = B0 + k
    pr = BT0 + k
    put(bt, f"A{rr}", f"=Price_Data!A{pr}", "lk", "dd-mmm-yyyy")
    put(bt, f"B{rr}", f"=Price_Data!C{pr}", "lk", PCT)
    put(bt, f"C{rr}", f"=-PERCENTILE(Price_Data!C{pr-250}:C{pr-1},{A['bt_p']})", "lk", PCT)
    put(bt, f"D{rr}", f"=IF(B{rr}<-C{rr},1,0)", "ca", NUM)
B1 = B0 + 249
BT = {}
summ = [
    ("T", "Observations (T)", f"=COUNT(B{B0}:B{B1})", NUM, "ca"),
    ("x", "Exceptions (x)", f"=SUM(D{B0}:D{B1})", NUM, "ca"),
    ("exp", "Expected exceptions (T x p)", f"=G{{T}}*{A['bt_p']}", NUM1, "lk"),
    ("rate", "Observed exception rate", "=G{x}/G{T}", PCT, "ca"),
    ("lr", "Kupiec likelihood-ratio statistic", None, NUM2, "ca"),
    ("crit", "Critical value (chi-square, 1 d.f.)", f"=CHIINV({A['bt_alpha']},1)", NUM2, "lk"),
    ("kres", "Kupiec result", '=IF(G{lr}<=G{crit},"Model not rejected","Model rejected")', None, "ca"),
    ("zone", "Basel traffic-light zone", f'=IF(G{{x}}<={A["t_bt_g"]},"Green",IF(G{{x}}<={A["t_bt_a"]},"Yellow","Red"))', None, "lk"),
]
r = 5
for key, *_ in summ:
    BT[key] = r
    r += 1
for key, lab, f, fmt, kind in summ:
    rr = BT[key]
    put(bt, f"F{rr}", lab)
    if key == "lr":
        p = A["bt_p"]
        f = (f"=IF(G{BT['x']}=0,-2*LN((1-{p})^G{BT['T']}),"
             f"-2*LN((1-{p})^(G{BT['T']}-G{BT['x']})*{p}^G{BT['x']})"
             f"+2*LN((1-G{BT['x']}/G{BT['T']})^(G{BT['T']}-G{BT['x']})*(G{BT['x']}/G{BT['T']})^G{BT['x']}))")
    else:
        for k_, v_ in BT.items():
            f = f.replace("{" + k_ + "}", str(v_))
    put(bt, f"G{rr}", f, kind, fmt)
put(bt, f"H{BT['lr']}", "LR = -2 ln[(1-p)^(T-x) p^x] + 2 ln[(1-x/T)^(T-x) (x/T)^x]", "i")
put(bt, f"H{BT['zone']}", "Basel: 0-4 Green, 5-9 Yellow, 10+ Red (250 days, 99%).", "i")

# ======================================================================
# 12. CAPITAL STRESS
# ======================================================================
cs = sheet("Capital_Stress", {"A": 52, "B": 14, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 46})
title(cs, "Capital stress test (standalone, 31-Mar-2026)", "Rs crore. Losses are applied instantly to CET1; RWA held constant; no profits or contingency provisions used (conservative).")
CS = {}
put(cs, "A4", "A. Starting position", bold=True)
base = [
    ("cet1", "CET1 capital", f"={NR('cet1_cap')}/10", NUM, "lk"),
    ("totcap", "Total capital (CET1 + AT1 + Tier 2)", f"={NR('tot_cap')}/10", NUM, "lk"),
    ("rwa", "Risk-weighted assets", f"={NR('rwa')}/10", NUM, "lk"),
    ("gadv", "Gross advances", f"={NR('gadv_close')}/10", NUM, "lk"),
    ("fv", "AFS + FVTPL investments", f"=Interest_Rate_Risk!B{IR['fv_book']}", NUM, "lk"),
    ("dur", "Assumed modified duration (years)", f"={A['dur']}", NUM1, "lk"),
    ("tax", "Effective tax rate (FY2026)", f"={I('tax','G')}/{I('pbt','G')}", PCT, "lk"),
    ("cet1_r", "CET1 ratio", "=B{cet1}/B{rwa}", PCT, "ca"),
    ("crar", "Total CRAR", "=B{totcap}/B{rwa}", PCT, "ca"),
    ("min_cet1", "Minimum CET1 (incl. buffers)", f"={A['min_cet1']}", PCT, "lk"),
    ("min_crar", "Minimum CRAR (incl. buffers)", f"={A['min_crar']}", PCT, "lk"),
    ("cont", "Memo: contingency provision not used", f"={I('contingency','G')}", NUM, "lk"),
    ("cop", "Memo: FY2026 core operating profit not used", f"={I('cop','G')}", NUM, "lk"),
]
r = 5
for key, *_ in base:
    CS[key] = r; r += 1
for key, lab, f, fmt, kind in base:
    for k_, v_ in CS.items():
        f = f.replace("{" + k_ + "}", str(v_))
    put(cs, f"A{CS[key]}", lab); put(cs, f"B{CS[key]}", f, kind, fmt)

r += 1
put(cs, f"A{r}", "B. Scenarios", bold=True); r += 1
header(cs, r, ["Item", "Baseline", "Moderate", "Severe credit", "Severe combined", "", "", "Basis"]); r += 1
sc_cols = ["B", "C", "D", "E"]
scen = [
    ("shk", "Additional GNPA (% of gross advances)", [A["shk_b"], A["shk_m"], A["shk_s"], A["shk_s"]], PCT, f"Assumptions {AID['shk_b']}-{AID['shk_s']}"),
    ("lgd", "Provision on new NPAs", [A["lgd_b"], A["lgd_m"], A["lgd_s"], A["lgd_s"]], PCT1, f"Assumptions {AID['lgd_b']}-{AID['lgd_s']}"),
    ("bp", "Parallel yield shock on AFS + FVTPL", ["0", A["bp_m"], "0", A["bp_s"]], PCT, f"Assumptions {AID['bp_m']}-{AID['bp_s']}"),
    ("cl", "Credit loss, pre-tax", None, NUM, "Gross advances x shock x provision rate"),
    ("ml", "Market (MTM) loss, pre-tax", None, NUM, "AFS+FVTPL x duration x yield shock"),
    ("tl", "Total loss, post-tax", None, NUM, "(Credit + MTM) x (1 - tax rate)"),
    ("s_cet1", "Stressed CET1 capital", None, NUM, ""),
    ("s_cet1r", "Stressed CET1 ratio", None, PCT, "RWA held constant"),
    ("s_crar", "Stressed total CRAR", None, PCT, ""),
    ("hd", "Headroom over minimum CET1 (pp)", None, NUM2, ""),
    ("res", "Result", None, None, "Pass if both minimums are met"),
]
for key, *_ in scen:
    CS["s_" + key if not key.startswith("s_") else key] = r; r += 1
for key, lab, vals, fmt, basis in scen:
    rr = CS["s_" + key if not key.startswith("s_") else key]
    put(cs, f"A{rr}", lab); put(cs, f"H{rr}", basis, "i")
    for j, c in enumerate(sc_cols):
        if vals is not None:
            v = vals[j]
            put(cs, f"{c}{rr}", f"={v}" if v != "0" else 0, "lk" if v != "0" else "in", fmt)
            continue
        if key == "cl":
            f = f"=$B${CS['gadv']}*{c}{CS['s_shk']}*{c}{CS['s_lgd']}"
        elif key == "ml":
            f = f"=$B${CS['fv']}*$B${CS['dur']}*{c}{CS['s_bp']}"
        elif key == "tl":
            f = f"=({c}{CS['s_cl']}+{c}{CS['s_ml']})*(1-$B${CS['tax']})"
        elif key == "s_cet1":
            f = f"=$B${CS['cet1']}-{c}{CS['s_tl']}"
        elif key == "s_cet1r":
            f = f"={c}{CS['s_cet1']}/$B${CS['rwa']}"
        elif key == "s_crar":
            f = f"=($B${CS['totcap']}-{c}{CS['s_tl']})/$B${CS['rwa']}"
        elif key == "hd":
            f = f"=({c}{CS['s_cet1r']}-$B${CS['min_cet1']})*100"
        elif key == "res":
            f = f'=IF(AND({c}{CS["s_cet1r"]}>=$B${CS["min_cet1"]},{c}{CS["s_crar"]}>=$B${CS["min_crar"]}),"Pass","Fail")'
        put(cs, f"{c}{rr}", f, "ca", fmt)

r += 1
put(cs, f"A{r}", "C. Sensitivity - stressed CET1 ratio by GNPA shock (rows) and provision rate (columns); no market shock", bold=True); r += 1
lgds = [0.40, 0.50, 0.60, 0.70, 0.80, 0.90]
put(cs, f"A{r}", "Additional GNPA (% of gross advances)  /  provision rate ->", bold=True)
for j, l in enumerate(lgds):
    put(cs, f"{chr(ord('B')+j)}{r}", l, "in", PCT1, bold=True).border = B_BOT
GH = r
r += 1
for i in range(10):
    s = 0.005 * (i + 1)
    put(cs, f"A{r}", s, "in", PCT).alignment = Alignment(horizontal="left")
    for j in range(len(lgds)):
        c = chr(ord("B") + j)
        put(cs, f"{c}{r}", f"=($B${CS['cet1']}-$B${CS['gadv']}*$A{r}*{c}${GH}*(1-$B${CS['tax']}))/$B${CS['rwa']}", "ca", PCT)
    r += 1
CS["grid_last"] = r - 1
put(cs, f"H{GH+1}", "Every cell stays above the 8.20% CET1 minimum unless the shock is extreme - see reverse stress test below.", "i")

r += 1
put(cs, f"A{r}", "D. Reverse stress test - how bad must it get to breach the minimum?", bold=True); r += 1
header(cs, r, ["Provision rate on new NPAs", "40%", "60%", "70%", "90%", "", "", "Reading"]); r += 1
rlgd = [0.40, 0.60, 0.70, 0.90]
CS["rev_lgd"] = r
put(cs, f"A{r}", "Provision rate (input)")
for j, l in enumerate(rlgd):
    put(cs, f"{chr(ord('B')+j)}{r}", l, "in", PCT1)
r += 1
CS["rev_cet1"] = r
put(cs, f"A{r}", "Additional GNPA that breaches CET1 minimum (% of advances)")
for j in range(4):
    c = chr(ord("B") + j)
    put(cs, f"{c}{r}", f"=($B${CS['cet1']}-$B${CS['min_cet1']}*$B${CS['rwa']})/($B${CS['gadv']}*{c}{CS['rev_lgd']}*(1-$B${CS['tax']}))", "ca", PCT1)
put(cs, f"H{r}", "Solve: CET1 - shock x advances x LGD x (1-t) = minimum x RWA", "i")
r += 1
CS["rev_mult"] = r
put(cs, f"A{r}", "...as a multiple of the current GNPA ratio (advances basis)")
for j in range(4):
    c = chr(ord("B") + j)
    put(cs, f"{c}{r}", f"={c}{CS['rev_cet1']}/Credit_Risk!$D${CR['mv_gnpa_adv']}", "lk", '0.0"x"')
r += 1
CS["rev_crar"] = r
put(cs, f"A{r}", "Additional GNPA that breaches total CRAR minimum (% of advances)")
for j in range(4):
    c = chr(ord("B") + j)
    put(cs, f"{c}{r}", f"=($B${CS['totcap']}-$B${CS['min_crar']}*$B${CS['rwa']})/($B${CS['gadv']}*{c}{CS['rev_lgd']}*(1-$B${CS['tax']}))", "ca", PCT1)

# ======================================================================
# 13. PEERS
# ======================================================================
pe = sheet("Peers", {"A": 24, "B": 12, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 9, "I": 12, "J": 60})
title(pe, "Peer benchmarking - 31 March 2026 (standalone)", "Ratios on gross / net ADVANCES basis for comparability (ICICI customer-assets ratios are 1.40% / 0.33%).")
header(pe, 4, ["Bank", "Gross NPA", "Net NPA", "PCR", "Total CRAR", "CET1", "Avg. LCR (Q4)", "Source", "Quality", "Note"])
peers = [
    ("ICICI Bank", 0.0144, 0.0035, "=Credit_Risk!G%d" % CR["pcr_calc"], "=AR_Notes!D%d" % N["crar_r"], "=AR_Notes!D%d" % N["cet1_r"], "=AR_Notes!G%d" % N["lcr_rep"], "S2,S3", "Primary", "GNPA/NNPA advances-basis ratios from S2 footnote."),
    ("HDFC Bank", 0.0115, 0.0038, "=1-11169/34061.19", 0.197, 0.173, 1.14, "S9", "Secondary", "PCR derived from reported amounts: 1 - NNPA Rs 11,169 cr / GNPA Rs 34,061 cr."),
    ("Axis Bank", 0.0123, 0.0037, 0.70, 0.1642, 0.1438, 1.17, "S8", "Primary", "CRAR/CET1 excluding FY26 profit (bank's headline basis)."),
    ("Kotak Mahindra Bank", 0.0120, 0.0025, 0.79, 0.224, 0.213, na, "S10", "Secondary", "LCR not captured."),
    ("State Bank of India", 0.0149, 0.0039, 0.7436, 0.154, 0.1229, na, "S11", "Secondary", "PCR excludes AUCA (91.97% including AUCA). LCR not captured."),
]
PE0 = 5
for k, row in enumerate(peers):
    rr = PE0 + k
    put(pe, f"A{rr}", row[0], bold=(k == 0))
    fmts = [PCT, PCT, PCT1, PCT, PCT, PCT1]
    for j, v in enumerate(row[1:7]):
        c = chr(ord("B") + j)
        if v == na:
            put(pe, f"{c}{rr}", na).alignment = Alignment(horizontal="right")
        elif isinstance(v, str) and v.startswith("="):
            put(pe, f"{c}{rr}", v, "lk" if "!" in v else "ca", fmts[j])
        else:
            put(pe, f"{c}{rr}", v, "in", fmts[j])
    put(pe, f"H{rr}", row[7]); put(pe, f"I{rr}", row[8]); put(pe, f"J{rr}", row[9], "i")
PE1 = PE0 + len(peers) - 1
r = PE1 + 1
put(pe, f"A{r}", "Peer median (excl. ICICI)", bold=True)
for j in range(6):
    c = chr(ord("B") + j)
    put(pe, f"{c}{r}", f"=MEDIAN({c}{PE0+1}:{c}{PE1})", "ca", [PCT, PCT, PCT1, PCT, PCT, PCT1][j], bold=True).border = B_TOP
PEM = r
r += 1
put(pe, f"A{r}", "ICICI vs median (pp)")
for j in range(6):
    c = chr(ord("B") + j)
    put(pe, f"{c}{r}", f"=({c}{PE0}-{c}{PEM})*100", "ca", NUM2)
r += 1
put(pe, f"A{r}", "ICICI rank (1 = best of 5)")
for j, better in enumerate(["low", "low", "high", "high", "high", "high"]):
    c = chr(ord("B") + j)
    order = 1 if better == "low" else 0
    put(pe, f"{c}{r}", f"=IF(ISNUMBER({c}{PE0}),RANK({c}{PE0},{c}{PE0}:{c}{PE1},{order}),\"n.a.\")", "ca", NUM)
r += 2
put(pe, f"A{r}", "Secondary sources are press reports of the banks' results; replace with the banks' own filings before external use.", "i")

# ======================================================================
# 14. RECONCILIATION
# ======================================================================
rc = sheet("Reconciliation", {"A": 5, "B": 62, "C": 15, "D": 15, "E": 12, "F": 10, "G": 12, "H": 60})
title(rc, "Reconciliation and cross-verification", "Each check compares two independent sources (or a recomputation with a reported figure). Status = OK if |difference| <= tolerance.")
header(rc, 4, ["#", "Check", "Value A", "Value B", "Difference", "Tolerance", "Status", "Value A source / Value B source / explanation"])
checks = []


def chk(lab, a_, b_, tol, fmt, expl):
    checks.append((lab, a_, b_, tol, fmt, expl))


for y, col in zip(YRS, YC):
    chk(f"{y} core operating profit: NII + non-interest income - opex vs reported (Rs cr)",
        f"={I('nii',col)}+{I('non_ii',col)}-{I('opex',col)}", f"={I('cop',col)}", 1, NUM, "Recomputed (Inputs) vs press release.")
for y, col in zip(YRS, YC):
    chk(f"{y} PAT: core op. profit - provisions + treasury - tax vs reported (Rs cr)",
        f"={I('cop',col)}-{I('prov',col)}+{I('treasury',col)}-{I('tax',col)}", f"={I('pat',col)}", 1, NUM, "Recomputed vs press release.")
ar10 = {"deposits": [10645.72, 11808.41, 14128.25, 16103.48, 17946.25], "advances": [8590.20, 10196.38, 11844.06, 13417.66, 15538.93],
        "net_worth": [1705.12, 2007.15, 2383.99, 2920.76, 3373.71], "total_assets": [14112.98, 15842.07, 18715.15, 21182.40, 23725.31],
        "pat": [233.39, 318.96, 408.88, 472.27, 501.47], "nii": [474.66, 621.29, 743.06, 811.65, 880.75]}
lab_map = {"deposits": "Deposits", "advances": "Net advances", "net_worth": "Net worth", "total_assets": "Total assets", "pat": "PAT", "nii": "NII"}
for k_, vals in ar10.items():
    for y, col, v in zip(YRS, YC, vals):
        chk(f"{y} {lab_map[k_]}: press release vs AR ten-year table (Rs cr)", f"={I(k_,col)}", round(v * 100, 2), round(max(2, abs(v) * 100 * 0.0002)), NUM,
            "Press release (Rs cr) vs AR p.135 (Rs bn x 100). Tolerance covers rounding.")
chk("FY2026 PAT: press release vs audited results (Rs cr)", f"={I('pat','G')}", 50146.64, 1, NUM2, "S1 vs S2 p.3.")
chk("FY2026 GNPA (customer assets): audited results vs AR MD&A (Rs cr)", f"={I('gnpa','G')}", f"={NR('mda_gnpa')}*100", 1, NUM, "S2 p.4 vs S3 p.129 (Rs bn x 100).")
chk("FY2026 CET1 ratio: CET1 capital / RWA vs reported", f"={NR('cet1_cap')}/{NR('rwa')}", f"={NR('cet1_r')}", 0.00005, PCT, "Recomputed from AR p.172 amounts vs reported ratio.")
chk("FY2026 CRAR: total capital / RWA vs reported", f"={NR('tot_cap')}/{NR('rwa')}", f"={NR('crar_r')}", 0.00005, PCT, "Recomputed vs reported (AR p.172).")
chk("FY2026 CRAR: Annual Report vs audited results", f"={NR('crar_r')}", 0.1718, 0.00005, PCT, "S3 p.172 vs S2 p.3.")
chk("FY2026 total capital = CET1 + AT1 + Tier 2 (Rs mn)", f"={NR('cet1_cap')}+{NR('at1_cap')}+{NR('t2_cap')}", f"={NR('tot_cap')}", 0.5, NUM1, "Internal arithmetic, AR p.172.")
chk("Q4 FY2026 LCR: HQLA / net outflows vs reported", f"=Liquidity_Risk!F{LQ['lcr']}", f"=Liquidity_Risk!F{LQ['lcr_rep']}", 0.00005, PCT, "Recomputed from AR p.173 vs reported.")
chk("FY2026 PCR: 1 - NNPA/GNPA (advances basis) vs reported", f"=Credit_Risk!G{CR['pcr_calc']}", f"={I('pcr','G')}", 0.0005, PCT1, "Matches only on ADVANCES basis; on customer-assets basis it is ~76.3% (definition difference).")
chk("FY2025 PCR: recomputed vs reported", f"=Credit_Risk!F{CR['pcr_calc']}", f"={I('pcr','F')}", 0.0005, PCT1, "AR p.199 vs S4.")
chk("FY2024 PCR: recomputed vs reported", f"=Credit_Risk!E{CR['pcr_calc']}", f"={I('pcr','E')}", 0.0005, PCT1, "AR p.199 opening balances vs S5.")
chk("FY2026 GNPA ratio (advances basis): recomputed vs audited footnote", f"=Credit_Risk!D{CR['mv_gnpa_adv']}", 0.0144, 0.00005, PCT, "AR p.198 vs S2 p.4 footnote 1.")
chk("FY2025 GNPA ratio (advances basis): recomputed vs audited footnote", f"=Credit_Risk!C{CR['mv_gnpa_adv']}", 0.0173, 0.00005, PCT, "AR p.199 vs S2 p.4 footnote 1.")
chk("FY2026 NPA roll-forward: opening + additions - reductions vs closing (Rs mn)", f"=Credit_Risk!D{CR['mv_close']}", f"=Credit_Risk!D{CR['mv_rep']}", 0.5, NUM1, "Internal arithmetic, AR p.198.")
chk("FY2025 NPA roll-forward (Rs mn)", f"=Credit_Risk!C{CR['mv_close']}", f"=Credit_Risk!C{CR['mv_rep']}", 0.5, NUM1, "Internal arithmetic, AR p.199.")
chk("FY2026 reductions: sum of components vs total (Rs mn)", f"={NR('red_upg')}+{NR('red_rec')}+{NR('red_two')}+{NR('red_wo')}", f"={NR('gnpa_red')}", 0.5, NUM1, "Internal arithmetic, AR p.198.")
chk("FY2026 net NPA additions: schedule (advances) vs MD&A (customer assets) (Rs bn)", f"=Credit_Risk!D{CR['mv_netadd']}/1000", f"={NR('mda_net_add')}", 0.5, NUM2, "Small gap = customer-assets vs advances basis. Explained.")
chk("FY2026 net NPAs: audited results (Rs cr) vs AR schedule (Rs mn / 10)", f"={I('nnpa','G')}", f"={NR('nnpa_close')}/10", 0.5, NUM2, "S2 p.4 vs S3 p.198.")
chk("FY2026 sector-wise advances total vs gross advances (Rs mn)", f"=AR_Notes!E{N['sec_tot']}", f"=AR_Notes!E{N['sec_print']}", 1, NUM1, "Sum of sectors vs printed total, AR p.211.")
chk("FY2026 sector-wise GNPA total vs gross NPAs (Rs mn)", f"=AR_Notes!F{N['sec_tot']}", f"={NR('gnpa_close')}", 1, NUM1, "AR p.211 vs AR p.198.")
chk("Maturity table: loans total vs balance sheet advances (Rs cr)", f"=AR_Notes!C{N['mat_tot']}/10", f"={I('advances','G')}", 1, NUM1, "AR p.178 vs S2 p.5.")
chk("Maturity table: deposits total vs balance sheet deposits (Rs cr)", f"=AR_Notes!E{N['mat_tot']}/10", f"={I('deposits','G')}", 1, NUM1, "AR p.178 vs S2 p.5.")
chk("Maturity table: borrowings total vs balance sheet (Rs cr)", f"=AR_Notes!F{N['mat_tot']}/10", f"={I('borrowings','G')}", 1, NUM1, "AR p.178 vs S2 p.5.")
chk("Maturity table: investments total vs balance sheet (Rs cr)", f"=AR_Notes!D{N['mat_tot']}/10", f"={I('investments','G')}", 1100, NUM1,
    "Difference ~Rs 1,000 cr (0.2%): maturity note uses 'investment securities'; balance sheet includes items not bucketed. Within tolerance, flagged.")
chk("Maturity table: sum of buckets vs printed total - loans (Rs mn)", f"=AR_Notes!C{N['mat_tot']}", f"=AR_Notes!C{N['mat_print']}", 1, NUM1, "Internal arithmetic, AR p.178.")
chk("Investment categories total vs balance sheet investments (Rs cr)", f"=({NR('inv_htm')}+{NR('inv_afs')}+{NR('inv_hft')}+{NR('inv_fvo')}+{NR('inv_sub')})/10", f"={I('investments','G')}", 1, NUM1, "AR p.183 vs S2 p.5.")
chk("FY2026 net worth: Inputs sum vs audited (Rs cr)", f"={I('net_worth','G')}", 337371.42, 2, NUM, "S2 p.5: 1,432.23 + 2,682.07 + 333,257.12.")
chk("Market data: return observations = price observations - 1", f"=Market_Risk!B{MK['dv_ret']}", f"=Market_Risk!B{MK['dv_px']}-1", 0, NUM, "Internal data validation.")
chk("Market data: duplicate dates", f"=Market_Risk!B{MK['dv_dup']}", 0, 0, NUM, "Internal data validation.")
chk("VaR window length = look-back assumption", f"=Market_Risk!B{MK['n']}", f"={A['win']}", 0, NUM, "Internal check.")
chk("Backtest observations = 250", f"=Backtest!G{BT['T']}", 250, 0, NUM, "Internal check.")
r = 5
RC0 = r
for k, (lab, a_, b_, tol, fmt, expl) in enumerate(checks):
    put(rc, f"A{r}", k + 1)
    put(rc, f"B{r}", lab, wrap=True)
    for col, v in (("C", a_), ("D", b_)):
        if isinstance(v, str):
            put(rc, f"{col}{r}", v, "lk" if "!" in v else "ca", fmt)
        else:
            put(rc, f"{col}{r}", v, "in", fmt)
    put(rc, f"E{r}", f"=C{r}-D{r}", "ca", fmt)
    put(rc, f"F{r}", tol, "in", fmt)
    put(rc, f"G{r}", f'=IF(ABS(E{r})<=F{r},"OK","CHECK")', "ca")
    put(rc, f"H{r}", expl, "i")
    r += 1
RC1 = r - 1
r += 1
put(rc, f"B{r}", "Number of checks", bold=True); put(rc, f"C{r}", f"=COUNTA(G{RC0}:G{RC1})", "ca", NUM)
RCN = r
r += 1
put(rc, f"B{r}", "Checks passed", bold=True); put(rc, f"C{r}", f'=COUNTIF(G{RC0}:G{RC1},"OK")', "ca", NUM)
RCOK = r

# ======================================================================
# 15. DASHBOARD
# ======================================================================
db = sheet("Dashboard", {"A": 5, "B": 50, "C": 13, "D": 9, "E": 12, "F": 12, "G": 10, "H": 70})
title(db, "ICICI Bank - risk dashboard (31-Mar-2026; market data to 04-Dec-2026)", "Status compares each metric with the thresholds in 'Assumptions'. Green = comfortable, Amber = watch, Red = action.")
header(db, 4, ["#", "Metric", "Value", "Better", "Green if", "Amber if", "Status", "What it measures"])
dash = [
    ("CREDIT RISK", None),
    ("Gross NPA ratio", f"={I('gnpa_r','G')}", PCT, "low", A["t_gnpa_g"], A["t_gnpa_a"], "Share of loans that have stopped paying (90+ days overdue)."),
    ("Net NPA ratio", f"={I('nnpa_r','G')}", PCT, "low", A["t_nnpa_g"], A["t_nnpa_a"], "Bad loans left after provisions - the part that could still hit capital."),
    ("Provision coverage ratio", f"={I('pcr','G')}", PCT1, "high", A["t_pcr_g"], A["t_pcr_a"], "How much of the bad-loan book is already provided for."),
    ("Gross slippage ratio (FY2026)", f"=Credit_Risk!D{CR['mv_slip']}", PCT, "low", A["t_slip_g"], A["t_slip_a"], "New bad loans in the year as % of good loans at the start."),
    ("Top-20 borrower exposure", f"={NR('top20_bor')}", PCT1, "low", A["t_conc_g"], A["t_conc_a"], "Concentration: loss from a few large names."),
    ("CAPITAL", None),
    ("CET1 ratio", f"={NR('cet1_r')}", PCT, "high", f"{A['min_cet1']}+{A['t_buf']}", A["min_cet1"], "Highest-quality loss-absorbing capital vs risk-weighted assets."),
    ("Total CRAR", f"={NR('crar_r')}", PCT, "high", f"{A['min_crar']}+{A['t_buf']}", A["min_crar"], "Total regulatory capital vs risk-weighted assets."),
    ("Leverage ratio", f"={NR('lev')}", PCT, "high", A["t_lev_g"], A["t_lev_a"], "Tier-1 capital vs total (unweighted) exposure."),
    ("Stressed CET1 - severe combined scenario", f"=Capital_Stress!E{CS['s_cet1r']}", PCT, "high", f"{A['min_cet1']}+{A['t_buf']}", A["min_cet1"], "CET1 after a severe credit + rate shock."),
    ("LIQUIDITY RISK", None),
    ("Liquidity coverage ratio (Q4 average)", f"=AR_Notes!G{N['lcr_rep']}", PCT1, "high", A["t_lcr_g"], A["min_lcr"], "Liquid assets vs 30-day stressed outflows."),
    ("Loan-to-deposit ratio", f"=Liquidity_Risk!F{LQ['ldr']}", PCT1, "low", A["t_ldr_g"], A["t_ldr_a"], "How much of the deposit base is lent out."),
    ("Worst use of RBI liquidity-gap limit (1-30 days)", f"=Liquidity_Risk!K{LQ['gap_util']}", PCT1, "low", A["t_gap_g"], A["t_gap_a"], "Short-term funding mismatch vs RBI tolerance."),
    ("INTEREST RATE AND MARKET RISK", None),
    ("Earnings-at-risk, +100 bp (abs, % of NII)", f"=ABS(Interest_Rate_Risk!B{IR['ear_pct']})", PCT, "low", A["t_ear_g"], A["t_ear_a"], "One-year change in NII for a parallel 1% rate move."),
    ("1-day 99% historical VaR (% of position)", f"=Market_Risk!B{MK['hv99']}", PCT, "low", A["t_var_g"], A["t_var_a"], "Daily loss exceeded only 1 day in 100 on the share."),
    ("VaR backtest exceptions (last 250 days)", f"=Backtest!G{BT['x']}", NUM, "low", A["t_bt_g"], A["t_bt_a"], "Days the loss exceeded VaR (expected ~2.5)."),
]
r = 5
n = 0
DB0 = r
for item in dash:
    if item[1] is None:
        put(db, f"B{r}", item[0], bold=True); r += 1; continue
    n += 1
    lab, f, fmt, better, g, am, what = item
    put(db, f"A{r}", n)
    put(db, f"B{r}", lab)
    put(db, f"C{r}", f, "lk", fmt)
    put(db, f"D{r}", "Lower" if better == "low" else "Higher")
    sym = "<=" if better == "low" else ">="
    put(db, f"E{r}", f"={g}", "lk", fmt).number_format = fmt
    put(db, f"F{r}", f"={am}", "lk", fmt)
    put(db, f"G{r}", f'=IF(C{r}{sym}E{r},"Green",IF(C{r}{sym}F{r},"Amber","Red"))', "ca")
    put(db, f"H{r}", what, "i")
    r += 1
DB1 = r - 1
r += 1
put(db, f"B{r}", "Summary", bold=True); r += 1
for s in ["Green", "Amber", "Red"]:
    put(db, f"B{r}", f"Metrics rated {s}"); put(db, f"C{r}", f'=COUNTIF(G{DB0}:G{DB1},"{s}")', "ca", NUM); r += 1
put(db, f"B{r}", "Reconciliation checks passed"); put(db, f"C{r}", f"=Reconciliation!C{RCOK}", "lk", NUM)
put(db, f"D{r}", f'="of "&Reconciliation!C{RCN}', "lk")
r += 2
put(db, f"B{r}", "Watch list - trends that are still Green but moving the wrong way", bold=True); r += 1
header(db, r, ["", "Item", "Value", "Unit", "", "", "", "Why it matters"], 1); r += 1
watch = [
    ("PCR change, FY2023 to FY2026", f"=({I('pcr','G')}-{I('pcr','D')})*100", NUM1, "pp", "Coverage has fallen ~7 pp: less cushion if bad loans rise."),
    ("Average CASA ratio change, FY2023 to FY2026", f"=({I('casa','G')}-{I('casa','D')})*100", NUM1, "pp", "Cheaper current/savings deposits are a smaller share of funding: higher funding cost, less stable base."),
    ("Credit cost change, FY2024 to FY2026", f"=(Credit_Risk!G{CR['ccost']}-Credit_Risk!E{CR['ccost']})*100", NUM2, "pp", "Provisions are rising from a cyclical low."),
    ("Agriculture (priority sector) gross NPA ratio, FY2026", f"=Credit_Risk!D{SC0}", PCT, "%", "Highest-risk sector: ~3x the bank-wide ratio, and still rising."),
    ("Top-10 borrower-group exposure, change FY2025 to FY2026", f"=Credit_Risk!E{CR['c_top10_grp']}", NUM, "bps", "Group concentration rose even as single-name concentration fell."),
    ("Advances growth vs deposit growth, FY2026", f"=(Liquidity_Risk!F{LQ['adv_g']}-Liquidity_Risk!F{LQ['dep_g']})*100", NUM1, "pp", "Loans grew faster than deposits: loan-to-deposit ratio is creeping up."),
    ("RBI-directed additional provision, agri PSL book", f"={I('rbi_agri','G')}", NUM, "Rs cr", "Compliance finding from RBI's annual supervisory review (Q3 FY2026)."),
]
for lab, f, fmt, unit, why in watch:
    put(db, f"B{r}", lab); put(db, f"C{r}", f, "lk", fmt); put(db, f"D{r}", unit); put(db, f"H{r}", why, "i")
    r += 1

# order sheets
order = ["Cover", "Dashboard", "Assumptions", "Sources", "Inputs", "AR_Notes", "Credit_Risk", "Liquidity_Risk",
         "Interest_Rate_Risk", "Market_Risk", "Backtest", "Capital_Stress", "Peers", "Reconciliation", "Price_Data"]
wb._sheets = [wb[s] for s in order]
for ws in wb.worksheets:
    ws.freeze_panes = None
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToHeight = 0
from openpyxl.workbook.properties import CalcProperties
wb.calculation = CalcProperties(fullCalcOnLoad=True)
wb["Price_Data"].freeze_panes = "A5"
wb["Backtest"].freeze_panes = "A5"
wb.save(OUT)
print("saved", OUT)
print("price rows", P0, P1, "VaR window", W0, W1, "backtest from", BT0)
