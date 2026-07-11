# bscpro-report-skill

Pull **every metrics report from [bscpro.com](https://bscpro.com)** automatically —
appointments, production, recruits, and licensing — export each to Excel, and get
a clean markdown table back. Built to hand to an AI agent as a drop-in "skill,"
but it also runs fine by hand.

Four scripts, one shared login/session/export pattern:

| Script | Report | Output |
|---|---|---|
| `scripts/download_appointments.js` | Appointments (Step 1–5 / FNA / Sales per trainee) | `reports/appointments_<range>.xlsx` + `reports/appointments_table.md` |
| `scripts/download_production.js` | Production (policies, points, baseshop points per agent) | `reports/production_<range>.xlsx` + `reports/production_table.md` |
| `scripts/download_recruits.js` | Recruit pipeline (SpeedFilter) | `reports/recruits_<range>.xlsx` + `reports/recruits_table.md` |
| `scripts/download_licensing.js` | Licensing tracker | `reports/licensing_latest.xlsx` + `reports/licensing_table.md` |

## Requirements

- **Node 18+**
- A **bscpro.com** login

## Setup

```bash
npm install                 # installs deps + Chromium for Playwright (postinstall)
cp .env.example .env        # then fill in BSC_PRO_EMAIL and BSC_PRO_PASSWORD
```

If `postinstall` doesn't run, install the browser manually:

```bash
npx playwright install chromium
```

## Usage

```bash
# One report at a time
node scripts/download_appointments.js
node scripts/download_production.js
node scripts/download_recruits.js
node scripts/download_licensing.js

# Or all four in sequence
npm run all
```

### Date ranges

Appointments, production, and recruits accept an optional range. Licensing is a
live snapshot (no range).

```bash
node scripts/download_production.js --start 2026-01-01 --end 2026-06-30
```

Defaults: **appointments** → current month; **production** and **recruits** →
All Time.

## How it works

1. **Login once, reuse the session.** The first run logs in with your `.env`
   credentials and saves the Playwright session to `.sessions/bscpro.json`.
   Later runs skip login until the session expires.
2. **Navigate → dismiss the notifications modal → set the date range → scroll to
   lazy-load all rows → click the site's Excel export.** The download is captured
   by Playwright and saved to `reports/`.
3. **Parse the `.xlsx`** into a markdown summary table, printed to the console and
   written to `reports/<report>_table.md`.

## Notes / gotchas

- Runs **headless**. bscpro.com uses jQuery date-range pickers and a global
  `export_table('excel')` / `.excel_export` trigger — if the site changes those,
  that's the part to adjust (the export block near the bottom of each script).
- Column parsing keys off exact header names (`Writing Agent`, `Appt. Type`,
  `Trainee`, `Code #`, `Licensing State`, etc.). If bscpro renames a column, update
  the matching `indexOf(...)` in that script's parser.
- Reports and spreadsheets are git-ignored — your data stays local.

## Security

- Credentials live only in `.env`, which is git-ignored. Nothing sensitive is committed.
- `.sessions/` (auth cookies) and `reports/` are git-ignored too.
- This automates access to **your own** bscpro.com account. Don't point it at
  accounts you're not authorized to use.

## License

MIT
