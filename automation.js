/**
 * automation.js
 * Real automation flow:
 * 1. Login to eportal.incometax.gov.in (PAN + Password only, no OTP, no CAPTCHA)
 * 2. Navigate to e-File → View Form 26AS
 * 3. TRACES opens automatically via SSO (no separate login)
 * 4. Select AY → View As HTML → Click View/Download
 * 5. Scrape all HTML table data
 * 6. Return structured JSON for Excel generation
 */

const puppeteer = require('puppeteer');

const PORTAL   = 'https://eportal.incometax.gov.in/iec/foservices/#/login';
const TIMEOUT  = 90000;

function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }

async function waitAndType(page, selector, text, timeout = 20000) {
  await page.waitForSelector(selector, { visible: true, timeout });
  await page.click(selector, { clickCount: 3 });
  await page.type(selector, text, { delay: 60 });
}

async function clickFirst(page, selectors, timeout = 10000) {
  for (const s of selectors) {
    try {
      await page.waitForSelector(s, { visible: true, timeout: 3000 });
      await page.click(s);
      return true;
    } catch(e) {}
  }
  return false;
}

// ─────────────────────────────────────────────────────────────────────────────
// MAIN: login + fetch 26AS HTML → return scraped data
// ─────────────────────────────────────────────────────────────────────────────
async function run({ loginId, password, ay }) {
  const browser = await puppeteer.launch({
    headless: true,
    args: [
      '--no-sandbox', '--disable-setuid-sandbox',
      '--disable-dev-shm-usage', '--disable-gpu',
      '--disable-blink-features=AutomationControlled',
      '--window-size=1366,768'
    ],
    defaultViewport: { width: 1366, height: 768 }
  });

  const page = await browser.newPage();
  page.setDefaultTimeout(TIMEOUT);
  page.setDefaultNavigationTimeout(TIMEOUT);

  // Hide automation fingerprint
  await page.setUserAgent('Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36');
  await page.evaluateOnNewDocument(() => {
    Object.defineProperty(navigator, 'webdriver', { get: () => undefined });
    window.chrome = { runtime: {} };
  });

  try {
    // ── STEP 1: Load login page ─────────────────────────────────────
    console.log('[1] Loading Income Tax Portal...');
    await page.goto(PORTAL, { waitUntil: 'networkidle2', timeout: TIMEOUT });
    await sleep(4000);

    // ── STEP 2: Enter User ID ───────────────────────────────────────
    console.log('[2] Entering User ID:', loginId);
    const userSel = await Promise.race([
      page.waitForSelector('input[formcontrolname="userId"]',     { visible:true, timeout:15000 }).then(()=>'input[formcontrolname="userId"]').catch(()=>null),
      page.waitForSelector('input[placeholder*="User ID"]',       { visible:true, timeout:15000 }).then(()=>'input[placeholder*="User ID"]').catch(()=>null),
      page.waitForSelector('input[placeholder*="PAN"]',           { visible:true, timeout:15000 }).then(()=>'input[placeholder*="PAN"]').catch(()=>null),
      page.waitForSelector('#userId',                             { visible:true, timeout:15000 }).then(()=>'#userId').catch(()=>null),
      page.waitForSelector('input[type="text"]',                  { visible:true, timeout:15000 }).then(()=>'input[type="text"]').catch(()=>null),
    ]);

    if (!userSel) {
      await page.screenshot({ path: '/tmp/err_userid.png' });
      throw new Error('Login page did not load properly. Please check your internet connection and try again.');
    }

    await waitAndType(page, userSel, loginId);
    await sleep(500);

    // Click Continue button
    const continued = await clickFirst(page, [
      'button[type="submit"]',
      'button.mat-flat-button',
      'button.mat-raised-button',
      'span.mat-button-wrapper',
      '.continue-btn',
    ]);
    if (!continued) await page.keyboard.press('Enter');
    await sleep(4000);

    // ── STEP 3: Enter Password ──────────────────────────────────────
    console.log('[3] Entering password...');
    const pwdSel = await Promise.race([
      page.waitForSelector('input[formcontrolname="password"]', { visible:true, timeout:15000 }).then(()=>'input[formcontrolname="password"]').catch(()=>null),
      page.waitForSelector('input[type="password"]',            { visible:true, timeout:15000 }).then(()=>'input[type="password"]').catch(()=>null),
      page.waitForSelector('#password',                         { visible:true, timeout:15000 }).then(()=>'#password').catch(()=>null),
    ]);

    if (!pwdSel) {
      await page.screenshot({ path: '/tmp/err_pwd.png' });
      throw new Error('Password field not found. Incorrect User ID or portal is down.');
    }

    await waitAndType(page, pwdSel, password);
    await sleep(500);

    const loggedIn = await clickFirst(page, [
      'button[type="submit"]',
      'button.mat-flat-button',
      'button.mat-raised-button',
      '.login-btn',
    ]);
    if (!loggedIn) await page.keyboard.press('Enter');

    console.log('[4] Waiting for dashboard...');
    await sleep(12000);

    // Check for error messages
    const bodyTxt = await page.evaluate(() => document.body.innerText || '').catch(() => '');
    const lower = bodyTxt.toLowerCase();
    if (lower.includes('invalid') || lower.includes('incorrect password') || lower.includes('does not exist')) {
      await browser.close();
      throw new Error('Invalid credentials. Please check your PAN / User ID and Password.');
    }
    if (lower.includes('locked')) {
      await browser.close();
      throw new Error('Your account is locked. Please unlock it on the portal first.');
    }

    console.log('[5] Logged in successfully!');

    // ── STEP 4: Navigate to View Form 26AS ─────────────────────────
    console.log('[6] Navigating to View Form 26AS...');

    // Try direct URL first
    await page.goto(
      'https://eportal.incometax.gov.in/iec/foservices/#/dashboard/viewForm26AS',
      { waitUntil: 'domcontentloaded', timeout: 30000 }
    ).catch(() => {});
    await sleep(5000);

    // Check if we're on TRACES now
    let tracesPage = await getTracesPage(browser, page);

    if (!tracesPage) {
      // Try menu click approach
      console.log('[7] Trying menu approach...');
      await page.evaluate(() => {
        const els = Array.from(document.querySelectorAll('a, span, li, button'));
        for (const el of els) {
          const txt = el.textContent.trim();
          if (txt === 'e-File' || txt === 'e-file') { el.click(); return; }
        }
      });
      await sleep(2000);

      await page.evaluate(() => {
        const els = Array.from(document.querySelectorAll('a, span, li, button'));
        for (const el of els) {
          const txt = el.textContent.trim();
          if (txt.includes('26AS') || txt.includes('View Form 26AS')) { el.click(); return; }
        }
      });
      await sleep(6000);
      tracesPage = await getTracesPage(browser, page);
    }

    if (!tracesPage) {
      // Last resort: navigate directly to TRACES via the known redirect
      await page.goto(
        'https://eportal.incometax.gov.in/iec/foservices/connect/view26AS?isPortalLogin=true',
        { waitUntil: 'domcontentloaded', timeout: 30000 }
      ).catch(() => {});
      await sleep(6000);
      tracesPage = await getTracesPage(browser, page);
    }

    if (!tracesPage) tracesPage = page; // fallback

    console.log('[8] TRACES page URL:', tracesPage.url());

    // ── STEP 5: Select AY on TRACES ────────────────────────────────
    console.log('[9] Selecting AY:', ay);
    await sleep(3000);

    // Select AY in dropdown
    await tracesPage.evaluate((ayVal) => {
      const selects = document.querySelectorAll('select');
      for (const sel of selects) {
        for (const opt of sel.options) {
          if (opt.text.includes(ayVal) || opt.value === ayVal || opt.value.includes(ayVal.replace('-',''))) {
            sel.value = opt.value;
            sel.dispatchEvent(new Event('change', { bubbles: true }));
            console.log('Selected AY:', opt.text);
            return;
          }
        }
      }
    }, ay).catch(() => {});
    await sleep(1000);

    // Select View As: HTML
    console.log('[10] Selecting View As: HTML...');
    await tracesPage.evaluate(() => {
      const selects = document.querySelectorAll('select');
      for (const sel of selects) {
        for (const opt of sel.options) {
          if (opt.text.trim() === 'HTML' || opt.value === 'HTML' || opt.value === 'html') {
            sel.value = opt.value;
            sel.dispatchEvent(new Event('change', { bubbles: true }));
            return;
          }
        }
      }
    }).catch(() => {});
    await sleep(1000);

    // Click View/Download button
    console.log('[11] Clicking View/Download...');
    await tracesPage.evaluate(() => {
      const inputs = document.querySelectorAll('input[type="submit"], input[type="button"], button');
      for (const btn of inputs) {
        const v = (btn.value || btn.textContent || '').trim();
        if (v.toLowerCase().includes('view') || v.toLowerCase().includes('download')) {
          btn.click(); return;
        }
      }
    }).catch(() => {});
    await sleep(8000);

    // Click confirm/submit if dialog appears
    await tracesPage.evaluate(() => {
      const btns = document.querySelectorAll('input[type="submit"], button[type="submit"]');
      for (const btn of btns) {
        const v = (btn.value || btn.textContent || '').toLowerCase();
        if (v.includes('submit') || v.includes('confirm') || v.includes('ok')) {
          btn.click(); return;
        }
      }
    }).catch(() => {});
    await sleep(5000);

    // Wait for data table to appear
    console.log('[12] Waiting for 26AS data...');
    await tracesPage.waitForSelector('table', { timeout: 60000 })
      .catch(() => console.warn('Table selector timeout — proceeding with current page'));
    await sleep(3000);

    // ── STEP 6: Scrape all data ─────────────────────────────────────
    console.log('[13] Scraping 26AS data...');
    const data = await scrapeAll(tracesPage, ay);

    console.log(`[14] Done! Deductors:${data.deductors.length} Txns:${data.transactions.length} TDS:₹${data.totalTDS.toLocaleString('en-IN')}`);

    await browser.close();
    return { success: true, data };

  } catch(err) {
    try { await browser.close(); } catch(e) {}
    throw err;
  }
}

// ── Get TRACES page from all open pages ──────────────────────────────────────
async function getTracesPage(browser, fallback) {
  const pages = await browser.pages();
  for (const p of pages) {
    const url = p.url();
    if (url.includes('tdscpc') || url.includes('traces')) return p;
  }
  const url = fallback.url();
  if (url.includes('tdscpc') || url.includes('traces')) return fallback;
  return null;
}

// ── Scrape all TRACES HTML tables ────────────────────────────────────────────
async function scrapeAll(page, ay) {
  return await page.evaluate((assessmentYear) => {
    const res = {
      assessmentYear,
      pan: '', assessee: '', fy: '',
      deductors: [], transactions: [],
      tcs: [], refunds: [],
      totalTDS: 0, totalEntries: 0
    };

    const bodyText = document.body.innerText || '';

    // ── Extract header info ──────────────────────────────────────────
    const panM = bodyText.match(/[A-Z]{5}[0-9]{4}[A-Z]/);
    if (panM) res.pan = panM[0];

    const fyM = bodyText.match(/Financial Year[:\s]+(\d{4}-\d{2,4})/i);
    if (fyM) res.fy = fyM[1];

    const nameM = bodyText.match(/Name of Assessee[:\s]+([A-Z ]+)(?:\n|Financial)/i);
    if (nameM) res.assessee = nameM[1].trim();

    // ── Parse all tables ─────────────────────────────────────────────
    const tables = document.querySelectorAll('table');
    let currentDeductor = null;
    let currentPart = 'I';
    const tanRe = /^[A-Z]{4}[0-9]{5}[A-Z]$/;
    const secRe = /^1[0-9]{2}[A-Z]?[A-Z]?$/;

    tables.forEach(tbl => {
      const tblTxt = tbl.innerText || '';

      if (tblTxt.includes('PART-I') || tblTxt.includes('Part-I') || tblTxt.includes('Tax Deducted at Source'))     currentPart = 'I';
      else if (tblTxt.includes('PART-VI') || tblTxt.includes('Tax Collected at Source'))                            currentPart = 'VI';
      else if (tblTxt.includes('PART-VII') || tblTxt.includes('Paid Refund'))                                       currentPart = 'VII';

      const rows = tbl.querySelectorAll('tr');
      rows.forEach(tr => {
        const cells = Array.from(tr.querySelectorAll('td, th'))
          .map(c => c.innerText.trim().replace(/\n/g,' '));
        if (cells.length < 2) return;

        // Check for TAN → deductor row
        const tanIdx = cells.findIndex(c => tanRe.test(c));
        if (tanIdx !== -1) {
          const tan = cells[tanIdx];
          // Name is the last non-number, non-empty cell before TAN
          const name = cells.slice(0, tanIdx)
            .filter(c => c.length > 2 && !/^[\d,.\s]+$/.test(c) && c !== 'Sr. No.' && c !== 'Name of Deductor')
            .pop() || '';
          // Amounts after TAN
          const numCells = cells.slice(tanIdx + 1).map(c => parseFloat(c.replace(/,/g,'')) || 0);
          const amt = numCells[0] || 0;
          const tds = numCells[1] || 0;
          const dep = numCells[2] || 0;

          if (currentPart === 'I') {
            currentDeductor = { name, tan, amount: amt, tds, deposited: dep };
            res.deductors.push(currentDeductor);
            res.totalTDS += tds;
          } else if (currentPart === 'VI') {
            res.tcs.push({ collector: name, tan, amount: amt, tcs: tds, deposited: dep });
          }
          return;
        }

        // Check for Section code → transaction row
        const secIdx = cells.findIndex(c => secRe.test(c));
        if (secIdx !== -1 && currentDeductor && currentPart === 'I') {
          const section = cells[secIdx];
          const txnDate = cells[secIdx + 1] || '';
          const status  = cells[secIdx + 2] || '';
          const numCells = cells.slice(secIdx + 3).map(c => parseFloat(c.replace(/,/g,'')) || 0);
          const amt = numCells[0] || 0;
          const tds = numCells[1] || 0;
          const dep = numCells[2] || 0;

          if (amt > 0 || tds > 0) {
            res.transactions.push({
              deductor: currentDeductor.name,
              tan: currentDeductor.tan,
              section, txnDate, status,
              amount: amt, tds, deposited: dep
            });
            res.totalEntries++;
          }
        }

        // Check for refund row
        if (currentPart === 'VII') {
          const numCells = cells.map(c => parseFloat(c.replace(/,/g,'')) || 0);
          if (numCells.some(n => n > 0)) {
            res.refunds.push({
              ay: cells[0] || assessmentYear,
              mode: cells[2] || '',
              issued: cells[3] || '',
              amount: numCells.find(n => n > 100) || 0,
              interest: numCells.find((n,i) => n > 0 && i > 3) || 0
            });
          }
        }
      });
    });

    return res;
  }, ay);
}

module.exports = { run };
