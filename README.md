# ICICI Bank – Risk Profile Analysis (FY2026)

A risk assessment of **ICICI Bank Limited** (standalone) built entirely from public disclosures. It covers **credit, liquidity, interest-rate, market and capital risk**, and each metric is reported against regulatory or documented thresholds, as a bank's risk-reporting team would do in a monthly risk pack.

- **Model:** [`model/ICICI_Bank_Risk_Analysis_FY2026.xlsx`](model/ICICI_Bank_Risk_Analysis_FY2026.xlsx). 15 sheets, fully formula-driven. Every input is traceable to a source and page number.
- **Report:** [`report/ICICI_Bank_Risk_Analysis_Report.pdf`](report/ICICI_Bank_Risk_Analysis_Report.pdf). 25 pages with charts, commentary, peer benchmarking and a risk dashboard. An editable `.pptx` is also included.

Balance-sheet date: **31 March 2026** (five-year history FY2022–FY2026). Market data runs to **4 December 2026**.

---

## Key findings

| Area | Result |
|---|---|
| Credit risk | Gross NPA ratio fell from 3.60% (FY22) to **1.40%**, and net NPA to **0.33%**. Provision coverage is **75.8%**, down ~7 pp since FY23. Gross slippage was **1.43%** of the standard book in FY26 |
| Liquidity risk | Average LCR **125.6%** (Q4 FY26), a surplus of ~Rs 98,000 crore of HQLA. No breach of RBI liquidity-gap tolerance limits (worst utilisation 17%) |
| Interest-rate risk | Asset-sensitive one-year repricing gap. Earnings-at-risk for +100 bp ≈ **1% of NII**. A +200 bp MTM loss on the AFS/FVTPL book ≈ **2.4% of CET1** |
| Market risk | 1-day 99% VaR on a Rs 1 crore position: **2.90%** (historical) / **3.20%** (parametric). 250-day backtest: 2 exceptions, Kupiec LR 0.11 < 3.84, **Basel green zone** |
| Capital | CET1 **16.35%** vs 8.20% minimum. Severe combined stress (+4% NPAs, +200 bp) takes CET1 to **14.23%**. The reverse stress test puts the breaking point at ~**17.8%** of advances turning bad |
| Watch list | Falling provision coverage, CASA ratio down ~5 pp, agriculture GNPA at 4.63%, rising group concentration, and an RBI-directed Rs 1,283 crore provision on the agricultural PSL book |

All 15 dashboard metrics are Green on current values. The forward-looking risks are earnings quality and funding mix, not solvency.

---

## Repository structure

```
model/     Excel risk model (Cover, Dashboard, Assumptions, Sources, Inputs, AR_Notes,
           Credit_Risk, Liquidity_Risk, Interest_Rate_Risk, Market_Risk, Backtest,
           Capital_Stress, Peers, Reconciliation, Price_Data)
report/    Risk report (PDF and PowerPoint)
scripts/   fetch_prices.py   - downloads daily prices (ICICIBANK.NS, ^NSEI)
           build_workbook.py - writes the Excel model (every metric is a live formula)
           export_data.py    - recalculates the workbook and exports chart data to JSON
           build_deck.js     - builds the PowerPoint report from that JSON
           fixzip.py         - packaging clean-up for compatibility with older PowerPoint
assets/    Report design assets
```

## Methodology

| Risk | Approach |
|---|---|
| Credit | NPA trend, provision coverage (recomputed and reconciled), credit cost, NPA roll-forward (slippage, upgrades, recoveries, write-offs), sector-wise NPA ratios, single-name and group concentration |
| Liquidity | Quarterly LCR (recomputed from HQLA / net outflows), loan-to-deposit ratio, CASA trend, depositor concentration, and a structural liquidity gap tested against RBI tolerance limits (5% / 10% / 15% / 20%) |
| Interest rate | Traditional repricing-gap analysis with time-weighted earnings-at-risk, plus duration-based MTM sensitivity of the fair-valued investment book |
| Market | Historical-simulation and variance-covariance VaR (95% / 99%), Expected Shortfall (97.5%), 10-day scaling, Kupiec proportion-of-failures test and the Basel traffic-light approach |
| Capital | Four stress scenarios (credit + yield shock), a 60-cell sensitivity grid and a reverse stress test against the CET1 and CRAR minimums |

**Data validation:** 70 reconciliation checks (sheet `Reconciliation`). These compare press releases with the audited results and the Annual Report, recompute reported ratios from their components, run NPA roll-forwards and sum checks, and validate the price data. Every residual difference is explained, for example why provision coverage reconciles only on the advances basis.

## Key assumptions and limitations

- Thresholds are regulatory where a regulatory limit exists. Otherwise they are analyst-set, with the rationale in the `Assumptions` sheet.
- VaR is computed on an observable position (ICICI Bank shares) because the bank's trading-book VaR is not disclosed.
- The repricing gap uses contractual maturity, which understates the repricing speed of floating-rate loans.
- The liquidity gap uses only the four balance-sheet lines disclosed by maturity bucket.
- The stress test is static: RWA is held constant, and no profits or contingency provisions are used (conservative).
- The modified duration of the AFS/FVTPL book (2.5 years) is assumed.
- Peer figures for HDFC Bank, Kotak Mahindra Bank and SBI come from press coverage of their results (secondary). Axis Bank figures come from its own results page.

## Reproduce

```bash
pip install -r requirements.txt
python scripts/fetch_prices.py        # downloads price data into data/ (not committed)
python scripts/build_workbook.py      # writes model/ICICI_Bank_Risk_Analysis_FY2026.xlsx
python scripts/export_data.py         # recalculates the model and writes build/data.json
npm install && npm run deck           # writes report/ICICI_Bank_Risk_Analysis_Report.pptx
```

The bank logo used in the report is not distributed with this repository. The deck builds without it.

## Data sources

- ICICI Bank: Annual Report 2025-26, audited results and quarterly performance reviews (Q4 FY2023–FY2026)
- Reserve Bank of India: Financial Stability Report (June 2026), Monetary Policy Statements, Liquidity Risk Management guidelines (7 Nov 2012)
- MoSPI / PIB national accounts estimates
- Axis Bank Q4 FY2026 results, and press coverage of HDFC Bank, Kotak Mahindra Bank and SBI results
- Yahoo Finance daily prices (via `yfinance`)

## Disclaimer

Prepared solely for academic and educational purposes from publicly available information. It is not investment advice. Thresholds, scenarios and assumptions are the author's own and do not represent the views of ICICI Bank or any regulator.

**Author:** Harsh Mundra, B.Tech Chemical Engineering, MNIT Jaipur
