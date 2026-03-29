# crm-season-sales-sync
A small automation/reporting project that turns CRM sales opportunity data into a live seasonal sales dashboard in Google Sheets

# Close CRM Seasonal Sales Sync for Google Sheets

Google Apps Script automation that pulls opportunity data from CRM, filters by season, and writes a live sales dashboard into Google Sheets

## What it does

This script:

- Connects to the CRM API
- Pulls all opportunities
- Filters opportunities by a target season (example: `FW26`)
- Separates `won` and `active` opportunities
- Builds a client-by-brand sales matrix
- Generates a summary dashboard with:
  - Grand Total
  - Won Opportunities Count
  - Open / Active Opportunities Count
  - Brand totals
  - Client totals
- Highlights the top 5 performers in green
- Supports an automated 15-minute refresh trigger

## Use case

Built for multi-brand sales environments where opportunity data in Close CRM needs to be turned into a simple live reporting dashboard for seasonal sales tracking.

## Stack

- Google Apps Script
- Google Sheets
- CRM API

## Key features

- Dynamic brand columns based only on brands with won sales
- Clean client-by-brand reporting layout
- Summary dashboard for leadership / sales visibility
- No duplicate tracking table required
- Rebuilds the sheet cleanly on each run
- Uses Script Properties for secure API key storage

## Setup

### 1. Create a Google Sheet
Create or open the Google Sheet you want to use.

### 2. Open Apps Script
In Google Sheets:

`Extensions → Apps Script`

### 3. Paste the script
Paste the contents of `Code.gs` into the Apps Script editor.

### 4. Add your API key securely
In Apps Script:

`Project Settings → Script Properties`

Add:

- Key: `CLOSE_API_KEY`
- Value: your CRM API key

### 5. Update config values in the script
Edit these values as needed:

```javascript
const MATRIX_SHEET_NAME = 'FW26';
const SUMMARY_SHEET_NAME = 'FW26 Summary';
const TARGET_SEASON = 'FW26';
