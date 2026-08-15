# Duka Ledger

A browser-only M-Pesa statement analytics dashboard for small retail businesses. It helps you understand cash flow, expenses, customer activity, and monthly trends without needing a backend or a signup flow.

## Features

- Upload M-Pesa CSV, Excel, or PDF statements
- Accept generic transaction CSVs with date, description, and amount fields
- Parse multiple files in one session
- View totals, inflows, outflows, fees, and net movement
- Explore trends by month and weekday
- Identify customer patterns and common transaction descriptions
- Read plain-English summaries and recommendations
- Use sample data instantly for testing
- Everything runs locally in the browser

## Tech stack

- Vite
- Chart.js
- Papa Parse
- XLSX
- Browser-side PDF parsing and analysis

## Run locally

```bash
npm install
npm run dev
```

Then open the local URL shown in the terminal, usually:

```text
http://localhost:5173/
```

## Production build

```bash
npm run build
```

## Deploy to GitHub Pages

This repository includes a GitHub Pages workflow for publishing the static app.

1. Push the project to GitHub.
2. In the GitHub repository settings, open Pages.
3. Set Source to GitHub Actions.
4. The workflow will build and deploy the site automatically.

## Notes

- No data is uploaded to a server.
- Files are parsed and analyzed entirely in the browser.
- Clearing the page or refreshing removes the uploaded dataset from the current session.
