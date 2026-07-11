/**
 * download_licensing.js
 * Logs into bscpro.com, opens the Licensing report, exports it to Excel,
 * parses each licensing record (name, code, recruiter, status, state, dates),
 * prints a markdown table sorted by status, and saves it to
 * reports/licensing_table.md.
 *
 * Usage:
 *   node scripts/download_licensing.js
 */

import { chromium } from 'playwright';
import dotenv from 'dotenv';
import path from 'path';
import { fileURLToPath } from 'url';
import fs from 'fs';
import xlsx from 'xlsx';

dotenv.config({ path: path.join(path.dirname(fileURLToPath(import.meta.url)), '..', '.env') });

const EMAIL = process.env.BSC_PRO_EMAIL;
const PASSWORD = process.env.BSC_PRO_PASSWORD;
const SESSION_FILE = path.join(path.dirname(fileURLToPath(import.meta.url)), '..', '.sessions', 'bscpro.json');
const REPORTS_DIR = path.join(path.dirname(fileURLToPath(import.meta.url)), '..', 'reports');

function parseLicensing(filePath) {
  const wb = xlsx.readFile(filePath);
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = xlsx.utils.sheet_to_json(ws, { header: 1 });
  const headers = rows[0];
  const nameIdx = headers.indexOf('Name');
  const codeIdx = headers.indexOf('Code');
  const startIdx = headers.indexOf('Start Date');
  const traineeIdx = headers.indexOf('Trainee');
  const statusIdx = headers.indexOf('Status');
  const stateIdx = headers.indexOf('Licensing State');
  const completedIdx = headers.indexOf('Completed License');
  const appointedIdx = headers.indexOf('appointed_date');

  return rows.slice(1).filter(r => r[nameIdx]).map(r => ({
    name: r[nameIdx],
    code: r[codeIdx] || '',
    startDate: r[startIdx] || '',
    trainee: (r[traineeIdx] || '').split(' - ')[0],
    status: r[statusIdx] || '',
    state: r[stateIdx] || '',
    completed: r[completedIdx] || '',
    appointed: r[appointedIdx] || '',
  }));
}

function buildTable(records) {
  const header = `| Name | Code | Start Date | Recruiter | Status | State | Licensed | Appointed |`;
  const divider = `|---|---|---|---|---|---|---|---|`;
  const rows = records
    .sort((a, b) => {
      const order = { 'New': 0, 'In Progress': 1, 'Completed': 2 };
      return (order[a.status] ?? 3) - (order[b.status] ?? 3);
    })
    .map(r => `| ${r.name} | ${r.code} | ${r.startDate} | ${r.trainee} | ${r.status} | ${r.state} | ${r.completed || ''} | ${r.appointed || ''} |`)
    .join('\n');
  return `${header}\n${divider}\n${rows}`;
}

function saveTable(name, title, table) {
  fs.mkdirSync(REPORTS_DIR, { recursive: true });
  const p = path.join(REPORTS_DIR, `${name}.md`);
  fs.writeFileSync(p, `# ${title}\n\n${table}\n`, 'utf8');
  console.log('[INFO] Markdown table saved to', p);
}

async function run() {
  if (!EMAIL || !PASSWORD) {
    console.error('[ERROR] Set BSC_PRO_EMAIL and BSC_PRO_PASSWORD in .env');
    process.exit(1);
  }
  const sessionExists = fs.existsSync(SESSION_FILE);
  const browser = await chromium.launch({ headless: true });
  const context = await browser.newContext({ acceptDownloads: true, ...(sessionExists ? { storageState: SESSION_FILE } : {}) });
  const page = await context.newPage();

  await page.goto('https://bscpro.com/dashboard', { waitUntil: 'domcontentloaded' });
  await page.waitForTimeout(1500);
  if (page.url().includes('/auth/login') || page.url().includes('/login')) {
    console.log('[INFO] Logging in...');
    await page.goto('https://bscpro.com/auth/login/', { waitUntil: 'domcontentloaded' });
    await page.waitForTimeout(1000);
    await page.fill('input[name="login"], input[type="email"], input[placeholder*="email" i]', EMAIL);
    await page.fill('input[type="password"], input[name="password"]', PASSWORD);
    await page.evaluate(() => { const btn = document.querySelector('input[type="submit"], button[type="submit"]'); if (btn) btn.click(); });
    await page.waitForURL(url => !url.toString().includes('/auth/login'), { timeout: 60000 });
    await page.waitForTimeout(1500);
    fs.mkdirSync(path.dirname(SESSION_FILE), { recursive: true });
    await context.storageState({ path: SESSION_FILE });
    console.log('[INFO] Session saved.');
  } else {
    console.log('[INFO] Session valid.');
  }

  await page.goto('https://bscpro.com/licensing', { waitUntil: 'networkidle' });
  await page.waitForTimeout(2000);
  await page.evaluate(() => { const m = document.getElementById('notifications_modal'); if(m){m.classList.remove('md-show'); const o=document.querySelector('.md-overlay');if(o)o.remove();} });
  await page.waitForTimeout(500);

  // Scroll to load all rows
  console.log('[INFO] Scrolling to load all rows...');
  let lastHeight = 0;
  for (let i = 0; i < 20; i++) {
    const h = await page.evaluate(() => { window.scrollTo(0, document.body.scrollHeight); return document.body.scrollHeight; });
    if (h === lastHeight) break;
    lastHeight = h;
    await page.waitForTimeout(600);
  }
  await page.waitForTimeout(500);

  console.log('[INFO] Exporting...');
  const [download] = await Promise.all([
    page.waitForEvent('download', { timeout: 30000 }),
    page.evaluate(() => export_table('excel')),
  ]);

  const savePath = path.join(REPORTS_DIR, 'licensing_latest.xlsx');
  fs.mkdirSync(REPORTS_DIR, { recursive: true });
  await download.saveAs(savePath);
  console.log('[INFO] Downloaded to:', savePath);
  await browser.close();

  const records = parseLicensing(savePath);
  const table = buildTable(records);
  console.log('\n[LICENSING TABLE]\n' + table);
  saveTable('licensing_table', 'Licensing Tracker', table);
  console.log('[DONE]');
}

run().catch(err => { console.error('[ERROR]', err.message); process.exit(1); });
