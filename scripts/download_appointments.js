/**
 * download_appointments.js
 * Logs into bscpro.com, opens the Appointments report for a date range,
 * exports it to Excel, parses per-trainee Step 1–5 / FNA / Sales counts,
 * prints a markdown table, and saves it to reports/appointments_table.md.
 *
 * Usage:
 *   node scripts/download_appointments.js                          # current month
 *   node scripts/download_appointments.js --start 2026-01-01 --end 2026-06-30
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

function getFileLabel(startDate, endDate) {
  if (!startDate) {
    const now = new Date();
    return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
  }
  const s = new Date(startDate);
  const e = new Date(endDate || Date.now());
  return `${s.getFullYear()}-${String(s.getMonth()+1).padStart(2,'0')}_to_${e.getFullYear()}-${String(e.getMonth()+1).padStart(2,'0')}`;
}

function parseAppointments(filePath) {
  const wb = xlsx.readFile(filePath);
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = xlsx.utils.sheet_to_json(ws, { header: 1 });

  const headers = rows[0];
  const typeIdx = headers.indexOf('Appt. Type');
  const traineeIdx = headers.indexOf('Trainee');

  const typeMap = {
    'Step 1': 'S1', 'Step 2': 'S2', 'Step 3': 'S3',
    'Step 4': 'S4', 'Step 5': 'S5', 'FNA': 'FNA',
    'Sales/Recruit': 'Sales', 'BPM/VGO': 'S1',
  };

  const counts = {};
  for (const row of rows.slice(1)) {
    const trainee = (row[traineeIdx] || '').split('\n')[0].trim();
    const rawType = (row[typeIdx] || '').trim();
    if (!trainee || !rawType) continue;
    const parts = rawType.split(',').map(s => s.trim());
    const types = parts.map(p => typeMap[p]).filter(Boolean);
    if (!types.length) continue;
    if (!counts[trainee]) counts[trainee] = { S1: 0, S2: 0, S3: 0, S4: 0, S5: 0, FNA: 0, Sales: 0 };
    for (const type of types) counts[trainee][type]++;
  }
  return counts;
}

function buildTable(counts) {
  const cols = ['S1', 'S2', 'S3', 'S4', 'S5', 'FNA', 'Sales'];
  const stepCols = ['S1', 'S2', 'S3', 'S4', 'S5'];
  const header = `| Name | S1 | S2 | S3 | S4 | S5 | FNA | Sales | Total Steps |\n|---|---|---|---|---|---|---|---|---|`;
  const rows = Object.entries(counts)
    .map(([name, c]) => ({ name, c, total: stepCols.reduce((sum, col) => sum + (c[col] || 0), 0) }))
    .sort((a, b) => b.total - a.total)
    .map(({ name, c, total }) => `| ${name} | ${cols.map(col => c[col] || 0).join(' | ')} | ${total} |`)
    .join('\n');
  return `${header}\n${rows}`;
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
  const context = await browser.newContext({
    acceptDownloads: true,
    ...(sessionExists ? { storageState: SESSION_FILE } : {}),
  });
  const page = await context.newPage();

  // --- SESSION CHECK / LOGIN ---
  await page.goto('https://bscpro.com/dashboard', { waitUntil: 'domcontentloaded' });
  await page.waitForTimeout(1500);
  if (page.url().includes('/auth/login') || page.url().includes('/login')) {
    console.log('[INFO] Session expired — logging in...');
    await page.goto('https://bscpro.com/auth/login/', { waitUntil: 'domcontentloaded' });
    await page.waitForTimeout(1000);
    await page.fill('input[name="login"], input[type="email"], input[placeholder*="email" i]', EMAIL);
    await page.fill('input[type="password"], input[name="password"]', PASSWORD);
    await page.evaluate(() => {
      const btn = document.querySelector('input[type="submit"], button[type="submit"]');
      if (btn) btn.click();
    });
    await page.waitForURL(url => !url.toString().includes('/auth/login'), { timeout: 60000 });
    await page.waitForTimeout(1500);
    fs.mkdirSync(path.dirname(SESSION_FILE), { recursive: true });
    await context.storageState({ path: SESSION_FILE });
    console.log('[INFO] Logged in and session saved.');
  } else {
    console.log('[INFO] Session valid — skipping login.');
  }

  // --- NAVIGATE TO APPOINTMENTS ---
  console.log('[INFO] Navigating to appointments...');
  await page.goto('https://bscpro.com/appointments', { waitUntil: 'networkidle' });
  await page.waitForTimeout(2000);

  // --- DISMISS MODAL ---
  await page.evaluate(() => {
    const modal = document.getElementById('notifications_modal');
    if (modal) {
      modal.classList.remove('md-show');
      const overlay = document.querySelector('.md-overlay');
      if (overlay) overlay.remove();
    }
  });
  await page.waitForTimeout(500);

  // --- SET DATE RANGE ---
  if (startDate) {
    const start = toPickerFormat(startDate);
    const end = toPickerFormat(endDate || new Date().toISOString().split('T')[0]);
    const rangeValue = `${start} - ${end}`;
    console.log('[INFO] Setting date range:', rangeValue);
    await page.evaluate((val) => {
      const input = document.querySelector('input[name="apppointment_date"]');
      if (!input) return;
      input.value = val;
      ['change', 'input', 'blur'].forEach(ev => input.dispatchEvent(new Event(ev, { bubbles: true })));
      if (window.jQuery) jQuery(input).trigger('change').trigger('apply.daterangepicker');
    }, rangeValue);
    await page.waitForTimeout(2000);
  } else {
    // Default: current month — already loaded.
    console.log('[INFO] Using default date range (current month).');
  }

  // --- SCROLL TO BOTTOM TO LOAD ALL ROWS ---
  console.log('[INFO] Scrolling to load all appointments...');
  let lastHeight = 0;
  for (let i = 0; i < 20; i++) {
    const newHeight = await page.evaluate(() => {
      window.scrollTo(0, document.body.scrollHeight);
      return document.body.scrollHeight;
    });
    if (newHeight === lastHeight) break;
    lastHeight = newHeight;
    await page.waitForTimeout(800);
  }
  await page.waitForTimeout(1000);

  // --- CLICK EXPORT DROPDOWN ---
  console.log('[INFO] Clicking Export...');
  const exportBtn = await page.$('button:has-text("Export"), a:has-text("Export"), [class*="export"], [data-toggle="dropdown"]:has-text("Export")');
  if (!exportBtn) { console.error('[ERROR] Export button not found'); await browser.close(); process.exit(1); }
  await exportBtn.click();
  await page.waitForTimeout(1000);

  console.log('[INFO] Clicking Excel option...');
  const excelLink = await page.$('a:has-text("Excel"), li:has-text("Excel") a, .dropdown-menu a:has-text("Excel")');
  if (!excelLink) { console.error('[ERROR] Excel option not found'); await browser.close(); process.exit(1); }

  const [download] = await Promise.all([
    page.waitForEvent('download', { timeout: 30000 }),
    excelLink.click(),
  ]);

  const fileLabel = getFileLabel(startDate, endDate);
  const savePath = path.join(REPORTS_DIR, `appointments_${fileLabel}.xlsx`);
  fs.mkdirSync(REPORTS_DIR, { recursive: true });
  await download.saveAs(savePath);
  console.log('[INFO] Downloaded to:', savePath);

  await browser.close();

  // --- PARSE AND SAVE TABLE ---
  console.log('[INFO] Parsing appointments...');
  const counts = parseAppointments(savePath);
  const table = buildTable(counts);
  const rangeLabel = startDate
    ? `${toPickerFormat(startDate)} – ${toPickerFormat(endDate || new Date().toISOString().split('T')[0])}`
    : fileLabel;
  console.log('\n[APPOINTMENT TABLE — ' + rangeLabel + ']\n' + table);
  saveTable('appointments_table', `Team Appointment Activity — ${rangeLabel}`, table);
  console.log('[DONE]');
}

run().catch(err => {
  console.error('[ERROR]', err.message);
  process.exit(1);
});
