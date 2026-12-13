# Fund Accounting Cash & Trade Reconciliation Engine

A web app that compares an internal fund ledger with a custodian bank statement, identifies the breaks between them and produces an Excel report with audit notes.

**Live demo:** _paste your .streamlit.app link here_

## The problem

Fund accounting teams need their books to agree with the custodian's records. Checking transactions line by line is slow, and small differences are easy to miss. This project automates the first pass so a reviewer can focus on the exceptions.

## What it does

- **Matches transactions** by trade ID, with a fallback on ticker, trade date and amount for mistyped IDs
- **Flags breaks** and labels each one by type
- **Summarizes results** with net cash variance, gross break exposure, match rate and break count
- **Drafts audit notes** using Google Gemini, with rule-based notes as a backup
- **Exports to Excel** with Summary, Exceptions and Matched sheets

## How it works

```mermaid
flowchart LR
    A[Ledger CSV] --> C[Clean data]
    B[Custodian CSV] --> C
    C --> D[Match transactions]
    D --> E[Matched trades]
    D --> F[Breaks]
    F --> G[Audit notes]
    E --> H[Excel report]
    G --> H
```

## Break types

| Break | Meaning |
|---|---|
| Amount, fee or rounding difference | The two records show different cash amounts |
| Timing or settlement date mismatch | The settlement dates differ |
| Ticker or quantity mismatch | The security or number of units differs |
| Trade ID mismatch | Same trade, recorded under different references |
| Missing in ledger or at custodian | Only one side has the transaction |
| Duplicate entry | The same trade ID appears more than once on one side |

## Try it

1. Open the live demo.
2. Click **Load Demo Fund Data**.
3. Review the **Breaks / Exceptions** tab and click **Generate AI Audit Notes**.
4. Click **Download Excel report**.

The demo uses mock data with 10 deliberately planted breaks.

## Input format

| Column | Required | Notes |
|---|---|---|
| `Trade_ID` | Yes | Reference shared by both systems |
| `Ticker` | Yes | Security identifier, or `CASH` |
| `Trade_Date` or `Date` | Yes | For example `2026-11-02` |
| `Amount` | Yes | Negative for money out |
| `Settle_Date` | No | Defaults to the trade date |
| `Quantity` | No | Compared when present in both files |

## Built with

Python, Pandas, Streamlit, openpyxl and the Google Gemini API.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

For AI notes, add `GEMINI_API_KEY` to `.streamlit/secrets.toml` or enter a key in the sidebar. Never commit your key to GitHub.

## Limitations

- This is a portfolio project, not a production accounting system.
- Transactions are matched one to one, so split or combined payments appear as breaks.
- It assumes a single currency.
- AI-written notes need human review.
- Use mock data only. Break rows are sent to Google when AI notes are generated.
