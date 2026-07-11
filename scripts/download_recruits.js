/**
 * download_recruits.js
 * Logs into bscpro.com, opens the recruit SpeedFilter report, exports it to
 * Excel, parses the recruit pipeline (name, code, recruiter, licensing dates,
 * status), prints a markdown table, and saves it to reports/recruits_table.md.
 *
 * Usage:
 *   node scripts/download_recruits.js                          # all time
 *   node scripts/download_recruits.js --start 2026-01-01 --end 2026-06-30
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
const MONTHS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];

function parseArgs() {
  const args = process.argv.slice(2);
  const get = (flag) => { const i = args.indexOf(flag); return i !== -1 ? args[i + 1] : null; };
  return { startDate: get('--start'), endDate: get('--end') };
}

function toPickerFormat(dateStr) {
  const [y, m, d] = dateStr.split('-').map(Number);
  return `${d} ${MONTHS[m - 1]} ${y}`;
}

function parseRecruits(filePath) {
  const wb = xlsx.readFile(filePath);
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = xlsx.utils.sheet_to_json(ws, { header: 1 });
  const headers = rows[0];
  const nameIdx = headers.indexOf('Name');
  const codeIdx = headers.indexOf('Code #');
  const recruiterIdx = headers.indexOf('Recruiter');
  const startIdx = headers.indexOf('Start Date');
  const levelIdx = headers.indexOf('Promotion Level');
  const completedIdx = headers.indexOf('Completed');
  const prelicenseIdx = headers.indexOf('Pre-license');
  const testIdx = headers.indexOf('Test Date');

  return rows.slice(1).filter(r => r[nameIdx]).map(r => ({
    name: r[nameIdx],
    code: r[codeIdx] || '',
    recruiter: r[recruiterIdx] || '',
    startDate: r[startIdx] || '',
    level: r[levelIdx] || '',
    prelicense: r[prelicenseIdx] || '',
    testDate: r[testIdx] || '',
    completed: r[completedIdx] || '',
  }));
}

function buildTable(recruits) {
  const header = `| Name | Code | Recruiter | Start Date | Level | Pre-license | Test Date | Completed |`;
  const divider = `|---|---|---|---|---|---|---|---|`;
  const rows = recruits.map(r =>
    `| ${r.name} | ${r.code} | ${r.recruiter} | ${r.startDate} | ${r.level} | ${r.prelicense} | ${r.testDate} | ${r.completed} |`
  ).join('\n');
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
  const { startDate, endDate } = parseArgs();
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

  await page.goto('https://bscpro.com/speedfilter_new', { waitUntil: 'networkidle' });
  await page.waitForTimeout(2000);
  await page.evaluate(() => { const m = document.getElementById('notifications_modal'); if(m){m.classList.remove('md-show'); const o=document.querySelector('.md-overlay');if(o)o.remove();} });
  await page.waitForTimeout(500);

  // Set date range
  let rangeLabel;
  if (startDate) {
    const start = toPickerFormat(startDate);
    const end = toPickerFormat(endDate || new Date().toISOString().split('T')[0]);
    rangeLabel = `${start} – ${end}`;
    console.log('[INFO] Setting date range:', rangeLabel);
    await page.evaluate((val) => {
      const input = document.querySelector('input[name="speedfilter_daterange"]');
      if (input && window.jQuery) { input.value = val; jQuery(input).trigger('apply.daterangepicker'); }
    }, `${start} - ${end}`);
    await page.waitForTimeout(2000);
  } else {
    // Default: click All preset
    await page.evaluate(() => {
      const input = document.querySelector('input[name="speedfilter_daterange"]');
      if (input && window.jQuery) jQuery(input).click();
    });
    await page.waitForTimeout(800);
    const allPreset = await page.$('.daterangepicker .ranges li:has-text("All"), .ranges li[data-range-key="All"]');
    if (allPreset) { await allPreset.click(); console.log('[INFO] Date range: All'); }
    await page.waitForTimeout(2000);
    rangeLabel = 'All Time';
  }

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

  const fileLabel = startDate ? `${startDate}_to_${endDate || 'now'}` : 'all';
  const savePath = path.join(REPORTS_DIR, `recruits_${fileLabel}.xlsx`);
  fs.mkdirSync(REPORTS_DIR, { recursive: true });
  await download.saveAs(savePath);
  console.log('[INFO] Downloaded to:', savePath);
  await browser.close();

  const recruits = parseRecruits(savePath);
  const table = buildTable(recruits);
  console.log(`\n[RECRUIT TABLE — ${rangeLabel}]\n` + table);
  saveTable('recruits_table', `Recruit Tracker — ${rangeLabel}`, table);
  console.log('[DONE]');
}

run().catch(err => { console.error('[ERROR]', err.message); process.exit(1); });
