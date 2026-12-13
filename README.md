# Fund Accounting Cash & Trade Reconciliation Engine

Python, Pandas, Streamlit and Gemini. All data in this project is mock data.

## Run it on your computer
1. Install Python 3.10 or newer.
2. In this folder: `pip install -r requirements.txt`
3. `streamlit run app.py`
4. Click **Load Demo Fund Data**, or upload `internal_ledger.csv` and `custodian_statement.csv`.

## Turn on AI notes (optional)
Create a key at https://aistudio.google.com. Paste it in the sidebar, or create `.streamlit/secrets.toml`:

    GEMINI_API_KEY = "your-key"

Never upload that file to GitHub. Without a key, the app writes rule-based notes.
Free-tier data may be used by Google, so never send real fund or client data.

## Put it online for your resume
1. Create a public GitHub repository and upload `app.py`, `requirements.txt` and `README.md`.
2. Sign in at https://share.streamlit.io with GitHub, create an app, pick the repository and `app.py`.
3. Under Advanced settings > Secrets, add the `GEMINI_API_KEY` line above.
4. Deploy, then test the link in a private browser window.

A public app using your key lets visitors spend your free quota.

## The 10 planted demo breaks
1 fee difference, 2 penny differences, 2 late settlements, 1 wrong ticker, 1 wrong trade ID,
1 dividend missing from the ledger, 1 trade missing at the custodian, 1 duplicate booking.
