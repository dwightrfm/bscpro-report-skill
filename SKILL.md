# Skill: Pull bscpro.com metrics

Instructions for an AI agent driving this repo.

## When to use

Trigger when the user asks to pull their bscpro numbers: "get my BSC Pro
production," "pull the recruit tracker," "how's team appointment activity," "who's
stuck in licensing," "sync my bscpro reports," etc. Pick the script that matches
the report; run all four (`npm run all`) for a full snapshot.

## Prerequisites (check first)

- `.env` exists with `BSC_PRO_EMAIL` and `BSC_PRO_PASSWORD`. If not, tell the user
  to `cp .env.example .env` and fill it in — do not proceed without it.
- `npm install` has been run at least once (deps + Chromium).

## Commands

```bash
node scripts/download_appointments.js [--start YYYY-MM-DD --end YYYY-MM-DD]
node scripts/download_production.js   [--start YYYY-MM-DD --end YYYY-MM-DD]
node scripts/download_recruits.js     [--start YYYY-MM-DD --end YYYY-MM-DD]
node scripts/download_licensing.js
npm run all
```

## What each produces

- An `.xlsx` in `reports/` (raw export)
- A markdown summary in `reports/<report>_table.md` (also printed to stdout)

Read the markdown table for the answer; open the `.xlsx` only if you need raw rows.

## Behavior notes for the agent

- Login happens once and is cached in `.sessions/bscpro.json`. If a run redirects
  to `/auth/login`, the session expired — the script re-logs in automatically.
- After two failed attempts on the same blocker, stop and surface it. Common
  causes: wrong credentials, a changed export trigger, or a renamed column header.
- Never print or log the contents of `.env`.

## Report reference

| Report | bscpro page | Default range |
|---|---|---|
| Appointments | `/appointments` | current month |
| Production | `/production_new` | All Time |
| Recruits | `/speedfilter_new` | All Time |
| Licensing | `/licensing` | live snapshot |
