# Fund Accounting and NAV Reporting Simulation

**A 12-Month Fund Accounting Project Developed in Microsoft Excel**

## 1. Project Overview

This project is a 12-month fund accounting and Net Asset Value (NAV) reporting simulation developed in Microsoft Excel. It demonstrates how core fund accounting activities can be organised, calculated, reconciled, validated and reported within a structured investment fund environment.

The simulation follows a hypothetical investment portfolio over the period **4 June 2025 to 3 June 2026**, using five publicly traded equities: Apple (AAPL), Microsoft (MSFT), NVIDIA (NVDA), Amazon (AMZN) and Alphabet (GOOGL).

The workbook brings together portfolio valuation, cash movements, investor capital activity, expense accruals, daily NAV calculations, profit and loss reporting, reconciliation procedures and internal accounting controls.

The project was designed to demonstrate practical understanding of fund accounting workflows and the use of Excel to support financial accuracy, reporting and control procedures.

**Project type:** Educational fund accounting simulation  
**Platform:** Microsoft Excel  
**Reporting currency:** USD  
**Simulation period:** 4 June 2025 – 3 June 2026  
**Portfolio:** Five listed equities

---

## 2. Project Objectives

The main objectives were to:

- Build a structured fund accounting workbook covering a 12-month reporting period.
- Calculate daily portfolio valuations and Net Asset Value.
- Monitor cash balances and investment holdings.
- Record investor subscriptions and redemptions.
- Maintain an investor share register and calculate NAV per share.
- Calculate and track accrued management, administration, custody and audit expenses.
- Prepare daily profit and loss calculations.
- Perform financial reconciliations across key accounting schedules.
- Implement validation checks and formula integrity controls.
- Produce an investor-facing summary report with financial charts.

---

## 3. Portfolio and Simulation Assumptions

The simulation uses the following opening portfolio:

| Investment | Opening Quantity |
|---|---:|
| Apple (AAPL) | 500 |
| Microsoft (MSFT) | 300 |
| NVIDIA (NVDA) | 200 |
| Amazon (AMZN) | 150 |
| Alphabet (GOOGL) | 100 |

Additional assumptions:

- Opening cash balance: **$100,000**.
- Opening investor shares: **100,000**.
- Investor subscriptions and redemptions are recorded as capital movements.
- Dividends and fund expenses are reflected in the cash and accounting schedules.
- Investment market values are calculated using the relevant valuation-date prices.
- Expenses are accrued daily using a 365-day annual basis.
- The opening investments are treated as the fund's initial portfolio holdings and are not deducted again from the opening cash balance.

The workbook uses simulated investor activity and fund expenses to demonstrate the accounting process. It is not connected to a live investment fund.

---

## 4. Methodology

### 4.1 Portfolio Valuation

Daily investment values are calculated by multiplying the quantity held in each security by its corresponding closing market price.

The individual security values are aggregated to determine the total investment portfolio value.

### 4.2 Cash Accounting

The cash ledger records opening cash, subscriptions, redemptions, dividend receipts and fund expense payments.

Cash movements are classified as inflows and outflows, with the running balance calculated throughout the simulation period.

### 4.3 Investor Capital Activity

Investor subscriptions and redemptions are recorded separately from investment performance.

The share register tracks changes in shares outstanding, while the investor pricing schedule checks the transaction NAV per share against the applicable daily NAV per share.

### 4.4 Expense Accruals

The workbook calculates daily accruals for:

- Management fees – 2.00% annually.
- Administration fees – 0.25% annually.
- Custody fees – 0.10% annually.
- Audit fees – $12,000 annually.

Accruals are calculated using a 365-day annual basis and tracked as fund liabilities. Actual expense payments are reflected in the cash ledger and reduce the outstanding accrued liability.

### 4.5 Daily NAV Calculation

Daily NAV is calculated using the relationship:

**NAV = Total Investment Market Value + Cash Balance − Accrued Expenses and Liabilities**

NAV per share is calculated as:

**NAV per Share = Net Asset Value ÷ Shares Outstanding**

Investor capital movements are tracked separately to avoid treating subscriptions and redemptions as investment income or losses.

### 4.6 Profit and Loss Reporting

The P&L schedule tracks changes in fund value after adjusting for investor capital movements.

It also presents investment performance components, including unrealised gains or losses, dividend income and accrued operating expenses.

### 4.7 Reconciliation

The project includes reconciliation procedures to compare related accounting records and identify differences.

These include cash balances, investor capital movements, shares outstanding, expense liabilities, investment market values, NAV and profit or loss.

---

## 5. Workbook Structure

The workbook is organised into dedicated worksheets, with each supporting a specific part of the accounting and reporting process.

| Worksheet | Purpose |
|---|---|
| FUND_SETUP | Contains the fund's opening parameters, reporting period and expense assumptions. |
| RAW AAPL | Source price data for Apple. |
| RAW MSFT | Source price data for Microsoft. |
| RAW NVDA | Source price data for NVIDIA. |
| RAW AMZN | Source price data for Amazon. |
| RAW GOOGL | Source price data for Alphabet. |
| PRICE_DATA | Consolidates security price records used for daily portfolio valuation and price validation. |
| TRANSACTIONS | Records and validates investment transaction information. |
| HOLDINGS | Tracks security quantities, acquisition costs, market values and unrealised gains or losses. |
| CASH_ACCOUNT | Maintains the cash ledger and running cash balance. |
| INVESTOR_ACTIVITY | Records investor subscriptions and redemptions and supports investor transaction pricing checks. |
| Share_Register | Tracks opening shares and changes in shares outstanding. |
| EXPENSE_ACCRUALS | Calculates daily fund expenses and tracks accrued liabilities. |
| DAILY_NAV | Calculates daily investment values, gross assets, liabilities, NAV, shares outstanding and NAV per share. |
| PNL | Reports daily and cumulative fund performance and detailed investment income and expenses. |
| RECONCILIATION | Compares key accounting balances and reports reconciliation differences and status. |
| CONTROLS | Consolidates accounting validation, formula integrity and reconciliation control checks. |
| INVESTOR_REPORT | Presents the fund's NAV, investor activity, P&L, portfolio composition and control summary through tables and charts. |

---

## 6. Internal Controls and Validation

Accuracy and consistency were important considerations throughout the project. Several checks were incorporated to identify discrepancies and validate the relationship between accounting schedules.

Key controls include:

**Cash reconciliation**
- Compares the cash ledger balance with the cash balance reflected in the NAV schedule.

**Investor capital reconciliation**
- Checks subscriptions and redemptions against investor activity records and their effect on fund capital.

**Share register validation**
- Checks that changes in shares outstanding agree with investor capital activity.

**Expense liability reconciliation**
- Checks accrued expenses against the expense accrual and payment records.

**Investment holdings validation**
- Compares security quantities and investment market values across the relevant schedules.

**NAV reconciliation**
- Checks the relationship between gross assets, accrued liabilities and closing NAV.

**Profit and loss reconciliation**
- Checks that reported fund performance agrees with the movement in NAV after adjusting for investor capital flows.

**Investor transaction pricing**
- Validates the NAV per share applied to investor transactions.

**Market price data validation**
- Checks price records for completeness, duplicate entries and valid data.

**Formula integrity**
- Uses formula error checks and formula completeness checks to identify potential calculation issues.

**Final accounting reconciliation**
- Compares expected closing NAV with the actual closing NAV.

The controls are designed to flag discrepancies for investigation rather than silently accepting inconsistent balances.

---

## 7. Excel Skills and Functions Applied

The project demonstrates the practical application of Microsoft Excel in a financial reporting environment, including:

- XLOOKUP
- SUMIF and SUMIFS
- COUNTIF and COUNTIFS
- IF and AND
- SUMPRODUCT
- Date calculations
- Formula-based reconciliations
- Conditional formatting
- Data validation and filtering
- Financial number formatting
- Charts and dashboard presentation
- Formula integrity checks

---

## 8. Reporting and Visualisation

The Investor Report worksheet provides a consolidated view of the simulated fund's financial position and performance.

It includes:

- Fund overview and NAV summary.
- Investor subscriptions and redemptions.
- Profit and loss summary.
- Portfolio composition.
- Asset allocation.
- NAV and return trends.
- Internal control summary.

Charts are incorporated to make key financial information easier to interpret.

---

## 9. Project Scope and Limitations

This is an independent educational simulation created for practical learning and portfolio demonstration.

It does not represent the accounting records of a live investment fund, nor does it constitute independently audited financial statements.

Investor transactions, expenses and operational activities are simulated. Market price data is used for the valuation exercise and has not been presented as independently verified fund-administration data.

The project demonstrates the application of accounting concepts, Excel calculations, reconciliation procedures and internal validation checks within a controlled learning environment.

---

## 10. Key Learning Outcomes

Through this project, I developed practical experience in:

- Understanding the relationship between portfolio valuation, cash, liabilities and NAV.
- Applying investor capital movements to fund accounting calculations.
- Tracking daily expense accruals and outstanding liabilities.
- Understanding NAV per share and investor transaction pricing.
- Reconciling financial information across interconnected worksheets.
- Building formula-based validation and control checks.
- Presenting financial information in a structured investor report.

The exercise reinforced the importance of accuracy, consistency, reconciliation and attention to detail in fund accounting and financial operations.

---

## 11. Repository Contents

- `FUND_ACCOUNTING_PROJECT_2_Formatted.xlsx` – Completed Excel simulation workbook.
- `README.md` – Project overview, objectives, methodology, workbook structure and controls.

---

**Disclaimer:** This project is for educational and portfolio demonstration purposes only. It is not investment advice, a live fund accounting system or an audited financial report.
---

## Project Screenshots

The following screenshots provide an overview of the workbook's key components, reporting outputs and validation processes.

### 1. Investor Report
The investor report presents the fund's NAV, investor activity, performance summary and portfolio allocation.

![Investor Report](screenshots/INVESTOR%20REPORT.png)

### 2. Daily NAV
The Daily NAV sheet tracks daily portfolio valuations, cash balances, accrued expenses, net asset value and NAV per share.

![Daily NAV](screenshots/DAILY%20NAV.png)

### 3. Controls Dashboard
The controls dashboard brings together the project's validation checks and accounting control results.

![Controls Dashboard](screenshots/CONTROLS.png)

### 4. Holdings
The holdings sheet tracks portfolio positions, quantities, acquisition costs, market values and unrealised gains or losses.

![Holdings](screenshots/HOLDINGS.png)

### 5. Reconciliation
The reconciliation schedule compares key accounting balances and highlights differences requiring investigation.

![Reconciliation](screenshots/RECONCILIATION.png)

