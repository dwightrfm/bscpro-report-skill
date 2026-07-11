/**
 * download_production.js
 * Logs into bscpro.com, opens the Production report, exports it to Excel,
 * aggregates per-agent policies / points / baseshop points, prints a markdown
 * table, and saves it to reports/production_table.md.
 *
 * Usage:
 *   node scripts/download_production.js                          # all time
 *   node scripts/download_production.js --start 2026-01-01 --end 2026-06-30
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

function parseProduction(filePath) {
  const wb = xlsx.readFile(filePath);
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = xlsx.utils.sheet_to_json(ws, { header: 1 });
  const headers = rows[0];
  const agentIdx = headers.indexOf('Writing Agent');
  const agentPtsIdx = headers.indexOf('Writing Agent Points');
  const bsPtsIdx = headers.indexOf('Baseshop Points');

  const agents = {};
  for (const row of rows.slice(1)) {
    const agent = (row[agentIdx] || '').trim();
    if (!agent) continue;
    if (!agents[agent]) agents[agent] = { policies: 0, points: 0, baseshopPoints: 0 };
    agents[agent].policies++;
    agents[agent].points += Number(row[agentPtsIdx]) || 0;
    agents[agent].baseshopPoints += Number(row[bsPtsIdx]) || 0;
  }
  return agents;
}

function buildTable(agents) {
  const header = `| Agent | Policies | Points Written | Baseshop Points |`;
  const divider = `|---|---|---|---|`;
  const rows = Object.entries(agents)
    .sort((a, b) => b[1].points - a[1].points)
    .map(([name, d]) => `| ${name} | ${d.policies} | ${d.points.toLocaleString()} | ${d.baseshopPoints.toLocaleString()} |`)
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

  await page.goto('https://bscpro.com/production_new', { waitUntil: 'networkidle' });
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
      const input = document.querySelector('input[name="production_daterange"]');
      if (!input || !window.jQuery) return;
      const picker = jQuery(input).data('daterangepicker');
      if (picker) {
        const parts = val.split(' - ');
        picker.setStartDate(parts[0]);
        picker.setEndDate(parts[1]);
        picker.updateElement();
        jQuery(input).trigger('apply.daterangepicker', picker);
      } else {
        input.value = val;
        ['change', 'input', 'blur'].forEach(ev => input.dispatchEvent(new Event(ev, { bubbles: true })));
      }
    }, `${start} - ${end}`);
    await page.waitForTimeout(2000);
  } else {
    // Default: All time
    console.log('[INFO] Setting date range: All');
    await page.evaluate(() => {
      const input = document.querySelector('input[name="production_daterange"]');
      if (input && window.jQuery) jQuery(input).click();
    });
    await page.waitForTimeout(800);
    const allPreset = await page.$('.daterangepicker .ranges li:has-text("All"), .ranges li[data-range-key="All"]');
    if (allPreset) await allPreset.click();
    await page.waitForTimeout(2000);
    rangeLabel = 'All Time';
  }

  console.log('[INFO] Exporting...');
  const [download] = await Promise.all([
    page.waitForEvent('download', { timeout: 30000 }),
    page.evaluate(() => { const el = document.querySelector('.excel_export'); if(el){ el.style.display='block'; el.click(); } }),
  ]);

  const fileLabel = startDate ? `${startDate}_to_${endDate || 'now'}` : 'all';
  const savePath = path.join(REPORTS_DIR, `production_${fileLabel}.xlsx`);
  fs.mkdirSync(REPORTS_DIR, { recursive: true });
  await download.saveAs(savePath);
  console.log('[INFO] Downloaded to:', savePath);
  await browser.close();

  const agents = parseProduction(savePath);
  const table = buildTable(agents);
  console.log('\n[PRODUCTION TABLE — ' + rangeLabel + ']\n' + table);
  saveTable('production_table', `Production Tracker — ${rangeLabel}`, table);
  console.log('[DONE]');
}

run().catch(err => { console.error('[ERROR]', err.message); process.exit(1); });
