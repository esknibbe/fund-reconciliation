# Fund Accounting Workbench

A web app for cash and trade reconciliation, general ledger analysis, grant tracking and nonprofit financial reporting.

**Live demo:** https://fund-reconciliation-edgczpp2ewbxzehq3yvuti.streamlit.app

All demo data is fictional.

## The demo company

Harbor Light Community Alliance is a fictional nonprofit offering education, health, food and housing programs. The **Company Overview** tab introduces it, and each other tab explains itself in plain English.

## Modules

| Tab | What you can do |
|---|---|
| **Reconciliation** | Match a fund ledger to a custodian statement and investigate breaks |
| **General Ledger** | View balances by program, function, grant and account |
| **Grant Tracking** | Compare spending with each award and flag problems |
| **ASC 958 Reports** | Produce simplified nonprofit financial statements |

## Cash and trade reconciliation

- Matches by trade ID, with a fallback on ticker, trade date and amount
- Separates results into Summary Metrics, Breaks / Exceptions and Matched Trades
- Reports net cash variance, gross break exposure, match rate and break count
- Drafts audit notes with Google Gemini, with rule-based notes as a backup
- Exports an Excel workbook with Summary, Exceptions and Matched sheets
- Includes an adjustable amount tolerance

| Break type | Meaning |
|---|---|
| Amount, fee or rounding difference | Cash amounts differ |
| Timing or date mismatch | Trade or settlement dates differ |
| Ticker or quantity mismatch | Security or number of units differs |
| Trade ID mismatch | Same trade under different references |
| Missing in ledger or at custodian | Only one side has the transaction |
| Duplicate entry | A trade ID appears more than once on one side |

```mermaid
flowchart LR
    A[Ledger CSV] --> C[Clean and match]
    B[Custodian CSV] --> C
    C --> D[Matched trades]
    C --> E[Breaks with audit notes]
    D --> F[Excel report]
    E --> F
```

## General ledger

A multi-dimensional ledger where each line carries an account, program, function and grant. Pick any two dimensions to build a summary table, view every journal line or download the ledger as CSV. Uploaded ledgers are checked for balanced entries.

## Grant tracking

Spending is calculated from the grant tag on ledger expenses. Each award shows the amount spent, amount remaining, percentage used and time elapsed, with one of these statuses: On track, Underspending, Spending fast, Overspent or Ended with unspent funds. Awards can be edited or added during a session; changes are not saved.

## ASC 958 reports

- Statement of Activities, split by donor restriction
- Statement of Financial Position
- Statement of Functional Expenses
- Statement of Cash Flows
- Excel export of all four

## Try it

1. Open the live demo. On **Reconciliation**, click **Load Demo Fund Data**. It contains 10 planted breaks.
2. Open **Breaks / Exceptions** and click **Generate AI Audit Notes**.
3. Explore the other tabs, which share a fictional nonprofit's ledger.

## Input formats

**Reconciliation (two CSV files):** `Trade_ID`, `Ticker`, `Trade_Date` (or `Date`) and `Amount` are required. `Settle_Date` and `Quantity` are optional.

**General ledger (one CSV file):** `Date`, `Entry`, `Account`, `Account_Type`, `Program`, `Function`, `Grant`, `Debit`, `Credit`. `Program` and `Grant` values may be blank.

- `Account_Type`: Asset, Liability, Net Assets, Revenue or Expense
- `Function` (required on expense lines): Program services, Management and general, or Fundraising
- For the cash flow statement, name the cash account `Cash` and the opening balance account `Opening net assets`

## Built with

Python, Pandas, NumPy, Streamlit, openpyxl and the Google Gemini API.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

For AI notes, add `GEMINI_API_KEY` to `.streamlit/secrets.toml`, or enter a key under **Matching and AI settings**. Never commit your key to GitHub.

## Limitations

- This is a portfolio demo, not a production accounting system or ERP.
- Transactions are matched one to one and assume a single currency.
- Grants are treated as unconditional contributions, and opening net assets as unrestricted.
- The financial statements are simplified and unaudited, with no note disclosures.
- AI-written notes need human review.
- Use mock data only. Break rows are sent to Google when AI notes are generated.
