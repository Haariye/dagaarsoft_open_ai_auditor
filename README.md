# DagaarSoft Open AI Auditor

DagaarSoft Open AI Auditor is a Frappe/ERPNext app for prompt-directed financial, stock, and transaction audit investigation with OpenAI.

It lets an authorized ERPNext user give a long audit prompt, compare two periods, run a broad audit plan, and download an Excel workbook with:

- Period A report data
- Period B report data
- Row-level differences
- General Ledger, Journal Entry, Sales Invoice, Purchase Invoice, Payment Entry, and Stock Ledger extracts where available
- AI findings for discrepancies, large changes, possible loss/gain causes, suspicious records, and follow-up questions

The app is designed for ERPNext/Frappe v15 and v16.

## Safe Access Model

The app runs inside ERPNext and uses the logged-in user's existing ERPNext permissions. It does not need passwords, cookies, or access tokens pasted into chat.

## Installation

From your bench server:

```bash
cd /path/to/frappe-bench
bench get-app /path/to/dagaarsoft_open_ai_auditor
bench --site your-site-name install-app dagaarsoft_open_ai_auditor
bench --site your-site-name clear-cache
bench restart
```

Then open **DagaarSoft Open AI Auditor Settings** in Desk and paste the OpenAI API key into the password field.

You can also set the API key through `site_config.json` or as an environment variable:

```bash
bench --site your-site-name set-config openai_api_key "sk-..."
export OPENAI_API_KEY="sk-..."
```

## Usage

1. Open ERPNext Desk.
2. Search for **DagaarSoft Open AI Auditor**.
3. Enter the company, periods, materiality, optional report names, and your long audit prompt.
4. Click **Run Audit**.
5. Download the generated Excel file from the result area.

Common report names:

- Profit and Loss Statement
- Balance Sheet
- Cash Flow

## Notes

- The app reads reports through ERPNext/Frappe report APIs and supporting ERPNext ledger tables.
- It uses OpenAI's Responses API.
- The OpenAI API key can be stored in **DagaarSoft Open AI Auditor Settings** as an encrypted Password field.
- Excel files are saved as private ERPNext File records.
- The Python/Frappe app name is `dagaarsoft_open_ai_auditor`. Do not build it with the hyphenated package name.

## If Bench Previously Installed The Hyphenated App Name

If you saw `No module named 'dagaarsoft-open-ai-auditor'` or
`No module named 'dagaarsoft_open_ai_auditor.dagaarsoft_open_ai_auditor'`,
remove the broken app folder and fetch the corrected version:

```bash
cd /home/dagaar/frappe-bench
rm -rf apps/dagaarsoft_open_ai_auditor apps/dagaarsoft-open-ai-auditor
bench clear-cache
bench get-app https://github.com/Haariye/dagaarsoft_open_ai_auditor.git --skip-assets
bench build --app dagaarsoft_open_ai_auditor
bench --site your-site-name install-app dagaarsoft_open_ai_auditor
```
