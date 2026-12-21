# InsightIQ — AI-Powered Business Reporting & Analytics Platform

InsightIQ is a business intelligence and financial reporting workspace for importing spreadsheet data, reviewing performance analytics, and preparing structured business report drafts.

## Run locally
1. Install Node.js (LTS).
2. Open this folder in VS Code.
3. Run `npm install`.
4. Run `npm run dev` and open the local URL printed in the terminal.

## Features
- Upload `.xlsx`, `.xls`, or `.csv` data.
- Reads Month, Product, Region, Revenue, Orders, Leads and optional Conversion columns.
- Calculates total revenue, orders, average order value and latest-period revenue change.
- Displays monthly revenue, product performance and regional sales charts.
- Includes reusable prompt templates for monthly performance, executive summary and sales insights.
- Generates a rule-based report draft, copies the prompt/report, and downloads the draft.
- Previews uploaded data and downloads a sample Excel template.
- Saves valid uploaded datasets in browser LocalStorage so they are restored after refresh; restoring sample data replaces the saved dataset.

## AI integration note
InsightIQ does not call an AI API automatically. Report drafts are generated locally from the data using rules. Reusable prompts can be copied into an AI assistant for AI-written narrative; review generated content and validate business decisions before sharing.

## Expected spreadsheet columns
`Month`, `Product`, `Region`, `Revenue`, `Orders`, `Leads`, `Conversion` (optional). Revenue should be numeric, without currency symbols.
