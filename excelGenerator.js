/**
 * excelGenerator.js — Generates structured Excel workbook from 26AS data
 * Uses ExcelJS for professional formatting with freeze panes, filters, colors.
 */

const ExcelJS = require('exceljs');

// ─── Theme Colors ─────────────────────────────────────────────────────────────
const COLORS = {
  headerBg:     '1E3A5F',
  headerFont:   'FFFFFF',
  subHeaderBg:  '2D5F8A',
  altRow:       'EBF3FB',
  borderColor:  'B8CCE4',
  summaryBg:    'D6E4F0',
  accentGold:   'F59E0B',
  successGreen: '10B981',
  warnYellow:   'FEF3C7',
  errorRed:     'FEE2E2',
  totalRowBg:   '1E3A5F',
  totalRowFont: 'FFFFFF',
};

/**
 * Generate complete Excel workbook
 * @param {Object} data - Scraped 26AS data
 * @param {Object} meta - { ay, pan }
 * @returns {Buffer} - Excel file buffer
 */
async function generate(data, { ay, pan }) {
  const wb = new ExcelJS.Workbook();

  wb.creator   = 'Smart 26AS Auto Downloader | Seema Soni';
  wb.created   = new Date();
  wb.modified  = new Date();
  wb.company   = 'Smart 26AS Tool';
  wb.subject   = `Form 26AS — ${pan} — AY ${ay}`;
  wb.keywords  = '26AS, TDS, Income Tax';

  // ── Sheet 1: Summary Dashboard ──────────────────────────────────────────────
  createSummarySheet(wb, data, { ay, pan });

  // ── Sheet 2: TDS Salary ──────────────────────────────────────────────────────
  createDataSheet(wb, 'TDS Salary', data.tdsSalary, getTDSColumns(), COLORS.headerBg);

  // ── Sheet 3: TDS Non Salary ──────────────────────────────────────────────────
  createDataSheet(wb, 'TDS Non-Salary', data.tdsNonSalary, getTDSColumns(), '1A3A6C');

  // ── Sheet 4: TCS ─────────────────────────────────────────────────────────────
  createDataSheet(wb, 'TCS', data.tcs, getTCSColumns(), '1F4E79');

  // ── Sheet 5: Advance Tax ─────────────────────────────────────────────────────
  createDataSheet(wb, 'Advance Tax', data.advanceTax, getChallanColumns(), '0F3460');

  // ── Sheet 6: Self Assessment ─────────────────────────────────────────────────
  createDataSheet(wb, 'Self Assessment Tax', data.selfAssessment, getChallanColumns(), '16213E');

  // ── Sheet 7: Refunds ─────────────────────────────────────────────────────────
  createDataSheet(wb, 'Refunds', data.refunds, getRefundColumns(), '003049');

  const buffer = await wb.xlsx.writeBuffer();
  return buffer;
}

// ─── Summary Sheet ────────────────────────────────────────────────────────────
function createSummarySheet(wb, data, { ay, pan }) {
  const ws = wb.addWorksheet('Summary Dashboard', {
    views: [{ showGridLines: true }]
  });

  ws.columns = [{ width: 35 }, { width: 22 }, { width: 22 }, { width: 22 }];

  // Title block
  mergeCellBlock(ws, 1, 1, 2, 4, `FORM 26AS — SUMMARY DASHBOARD`, {
    font: { bold: true, size: 16, color: { argb: COLORS.headerFont }, name: 'Calibri' },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerBg } },
    alignment: { horizontal: 'center', vertical: 'middle' }
  });

  mergeCellBlock(ws, 3, 1, 3, 4, `PAN: ${pan}   |   Financial Year: ${ay}   |   Data up to: ${data.dataUpTo || new Date().toLocaleDateString('en-IN')}   |   Generated: ${new Date().toLocaleDateString('en-IN')}`, {
    font: { size: 10, color: { argb: 'AAAAAA' }, italic: true },
    fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: '0D1117' } },
    alignment: { horizontal: 'center' }
  });

  ws.addRow([]);

  // ── TDS Summary ──────────────────────────────────────────────────────────────
  addSectionHeader(ws, 'SECTION-WISE TDS SUMMARY', 4);

  addHeaderRow(ws, ['Section', 'Deductor Count', 'Total Amount Paid (₹)', 'Total TDS (₹)']);

  const sectionMap = {};
  [...data.tdsSalary, ...data.tdsNonSalary].forEach(row => {
    const sec = row['Section'] || 'Unknown';
    if (!sectionMap[sec]) sectionMap[sec] = { count: new Set(), amount: 0, tds: 0 };
    sectionMap[sec].count.add(row['TAN'] || row['Deductor Name']);
    sectionMap[sec].amount += parseNum(row['Amount Paid (₹)'] || row['Amount Paid']);
    sectionMap[sec].tds    += parseNum(row['TDS Deducted (₹)'] || row['TDS Deducted']);
  });

  let totalAmt = 0, totalTDS = 0;
  Object.entries(sectionMap).forEach(([sec, vals], i) => {
    const r = ws.addRow([sec, vals.count.size, vals.amount, vals.tds]);
    styleDataRow(r, i, ws);
    totalAmt += vals.amount;
    totalTDS += vals.tds;
  });

  addTotalRow(ws, ['TOTAL', '', totalAmt, totalTDS]);
  ws.addRow([]);

  // ── Party-wise Summary ───────────────────────────────────────────────────────
  addSectionHeader(ws, 'PARTY-WISE TDS SUMMARY (TOP 10)', ws.rowCount + 1);
  addHeaderRow(ws, ['Deductor Name', 'TAN', 'Total Amount Paid (₹)', 'Total TDS Deducted (₹)']);

  const partyMap = {};
  [...data.tdsSalary, ...data.tdsNonSalary].forEach(row => {
    const key = row['TAN'] || row['Deductor Name'] || 'Unknown';
    if (!partyMap[key]) partyMap[key] = { name: row['Deductor Name'] || key, tan: row['TAN'] || '', amount: 0, tds: 0 };
    partyMap[key].amount += parseNum(row['Amount Paid (₹)'] || row['Amount Paid']);
    partyMap[key].tds    += parseNum(row['TDS Deducted (₹)'] || row['TDS Deducted']);
  });

  Object.entries(partyMap)
    .sort((a,b) => b[1].tds - a[1].tds)
    .slice(0, 10)
    .forEach(([, vals], i) => {
      const r = ws.addRow([vals.name, vals.tan, vals.amount, vals.tds]);
      styleDataRow(r, i, ws);
    });
  ws.addRow([]);

  // ── Tax Credit Reconciliation ────────────────────────────────────────────────
  addSectionHeader(ws, 'TAX CREDIT RECONCILIATION', ws.rowCount + 1);

  const totalTDSSalary    = sumField(data.tdsSalary, 'TDS Deposited (₹)');
  const totalTDSNonSalary = sumField(data.tdsNonSalary, 'TDS Deposited (₹)');
  const totalTCS          = sumField(data.tcs, 'TCS Deposited (₹)');
  const totalAdvance      = sumField(data.advanceTax, 'Total Tax (₹)');
  const totalSelf         = sumField(data.selfAssessment, 'Total Tax (₹)');
  const totalRefund       = sumField(data.refunds, 'Amount (₹)');
  const grossCredit       = totalTDSSalary + totalTDSNonSalary + totalTCS + totalAdvance + totalSelf;

  const reconData = [
    ['TDS on Salary (Deposited)',        totalTDSSalary],
    ['TDS Non-Salary (Deposited)',        totalTDSNonSalary],
    ['TCS (Deposited)',                   totalTCS],
    ['Advance Tax',                       totalAdvance],
    ['Self Assessment Tax',               totalSelf],
    ['Total Tax Credit',                  grossCredit],
    ['Refunds',                           totalRefund],
    ['Net Tax Credit (after Refunds)',     grossCredit - totalRefund],
  ];

  reconData.forEach(([label, val], i) => {
    const r = ws.addRow([label, '', val, '']);
    styleDataRow(r, i, ws);
    if (label.includes('Total') || label.includes('Net')) {
      r.font = { bold: true };
      r.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.summaryBg } };
    }
    formatCurrencyCell(r.getCell(3));
  });

  // Disclaimer
  ws.addRow([]);
  const discRow = ws.addRow(['⚠ This tool does not store credentials. Processing happens securely. Data sourced from Income Tax Portal.']);
  discRow.getCell(1).font = { italic: true, size: 9, color: { argb: '999999' } };
  ws.mergeCells(`A${discRow.number}:D${discRow.number}`);
}

// ─── Data Sheet ───────────────────────────────────────────────────────────────
function createDataSheet(wb, sheetName, rows, columns, headerColor) {
  const ws = wb.addWorksheet(sheetName, {
    views: [{ state: 'frozen', xSplit: 0, ySplit: 2 }]
  });

  ws.columns = columns.map(c => ({
    header: '',
    key: c.key,
    width: c.width || 18
  }));

  // Title row
  const titleRow = ws.getRow(1);
  ws.mergeCells(`A1:${colLetter(columns.length)}1`);
  titleRow.getCell(1).value = sheetName.toUpperCase();
  titleRow.getCell(1).font  = { bold: true, size: 12, color: { argb: 'FFFFFF' }, name: 'Calibri' };
  titleRow.getCell(1).fill  = { type: 'pattern', pattern: 'solid', fgColor: { argb: headerColor } };
  titleRow.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };
  titleRow.height = 28;

  // Header row
  const hRow = ws.getRow(2);
  columns.forEach((col, i) => {
    const cell = hRow.getCell(i + 1);
    cell.value = col.header;
    cell.font  = { bold: true, color: { argb: 'FFFFFF' }, size: 10 };
    cell.fill  = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.subHeaderBg } };
    cell.alignment = { horizontal: 'center', wrapText: true };
    cell.border = {
      top:    { style: 'thin', color: { argb: COLORS.borderColor } },
      bottom: { style: 'thin', color: { argb: COLORS.borderColor } },
      left:   { style: 'thin', color: { argb: COLORS.borderColor } },
      right:  { style: 'thin', color: { argb: COLORS.borderColor } }
    };
  });
  hRow.height = 32;

  // Auto filter
  ws.autoFilter = { from: { row: 2, column: 1 }, to: { row: 2, column: columns.length } };

  // Data rows
  if (!rows || rows.length === 0) {
    const r = ws.addRow(['No data available for this section.']);
    r.getCell(1).font = { italic: true, color: { argb: '999999' } };
    ws.mergeCells(`A3:${colLetter(columns.length)}3`);
    return;
  }

  rows.forEach((row, idx) => {
    const values = columns.map(col => row[col.header] || row[col.key] || '');
    const r = ws.addRow(values);
    styleDataRow(r, idx, ws, columns);

    // Conditional: highlight mismatches (TDS Deducted ≠ TDS Deposited)
    const deducted  = parseNum(row['TDS Deducted (₹)'] || row['TDS Deducted'] || 0);
    const deposited = parseNum(row['TDS Deposited (₹)'] || row['TDS Deposited'] || 0);
    if (deducted > 0 && Math.abs(deducted - deposited) > 10) {
      r.eachCell(cell => {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.warnYellow } };
      });
    }
  });

  // Total row
  const totalRow = ws.addRow(
    columns.map(col =>
      col.isCurrency
        ? rows.reduce((s, r) => s + parseNum(r[col.header] || r[col.key] || 0), 0)
        : col.header === columns[0].header ? 'TOTAL' : ''
    )
  );
  totalRow.eachCell((cell, ci) => {
    cell.font = { bold: true, color: { argb: COLORS.headerFont } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.headerBg } };
    if (columns[ci-1]?.isCurrency) formatCurrencyCell(cell);
  });
}

// ─── Column Definitions ───────────────────────────────────────────────────────
function getTDSColumns() {
  return [
    { header: 'Financial Year',    key: 'ay',     width: 16 },
    { header: 'Deductor Name',      key: 'name',   width: 32 },
    { header: 'TAN',                key: 'tan',    width: 14 },
    { header: 'PAN of Deductee',    key: 'pan',    width: 16 },
    { header: 'Section',            key: 'sec',    width: 10 },
    { header: 'Quarter',            key: 'qtr',    width: 9  },
    { header: 'Transaction Date',   key: 'date',   width: 16 },
    { header: 'Amount Paid (₹)',    key: 'amt',    width: 18, isCurrency: true },
    { header: 'TDS Deducted (₹)',   key: 'dec',    width: 18, isCurrency: true },
    { header: 'TDS Deposited (₹)',  key: 'dep',    width: 18, isCurrency: true },
    { header: 'Status',             key: 'status', width: 10 },
    { header: 'Remarks',            key: 'rem',    width: 22 },
  ];
}

function getTCSColumns() {
  return [
    { header: 'Financial Year',    key: 'ay',   width: 16 },
    { header: 'Collector Name',     key: 'name', width: 32 },
    { header: 'TAN',                key: 'tan',  width: 14 },
    { header: 'Section',            key: 'sec',  width: 10 },
    { header: 'Quarter',            key: 'qtr',  width: 9  },
    { header: 'Transaction Date',   key: 'date', width: 16 },
    { header: 'Amount Collected (₹)',key: 'amt', width: 20, isCurrency: true },
    { header: 'TCS Collected (₹)', key: 'col',  width: 18, isCurrency: true },
    { header: 'TCS Deposited (₹)', key: 'dep',  width: 18, isCurrency: true },
    { header: 'Status',             key: 'st',   width: 10 },
  ];
}

function getChallanColumns() {
  return [
    { header: 'Financial Year',    key: 'ay',    width: 16 },
    { header: 'BSR Code',           key: 'bsr',   width: 12 },
    { header: 'Challan Serial No',  key: 'csn',   width: 18 },
    { header: 'Date of Deposit',    key: 'date',  width: 16 },
    { header: 'Tax Amount (₹)',     key: 'tax',   width: 18, isCurrency: true },
    { header: 'Surcharge (₹)',      key: 'sur',   width: 15, isCurrency: true },
    { header: 'Education Cess (₹)', key: 'cess',  width: 18, isCurrency: true },
    { header: 'Penalty (₹)',        key: 'pen',   width: 14, isCurrency: true },
    { header: 'Total Tax (₹)',      key: 'total', width: 16, isCurrency: true },
    { header: 'Remarks',            key: 'rem',   width: 22 },
  ];
}

function getRefundColumns() {
  return [
    { header: 'Financial Year',     key: 'ay',   width: 16 },
    { header: 'Refund Issued',       key: 'date', width: 16 },
    { header: 'Mode',                key: 'mode', width: 12 },
    { header: 'Amount (₹)',          key: 'amt',  width: 16, isCurrency: true },
    { header: 'Transaction Reference',key: 'ref', width: 26 },
  ];
}

// ─── Helpers ──────────────────────────────────────────────────────────────────
function addSectionHeader(ws, text) {
  const r = ws.addRow([text]);
  ws.mergeCells(`A${r.number}:D${r.number}`);
  r.getCell(1).font = { bold: true, size: 11, color: { argb: COLORS.headerFont } };
  r.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.subHeaderBg } };
  r.getCell(1).alignment = { horizontal: 'left', indent: 1 };
  r.height = 22;
}

function addHeaderRow(ws, headers) {
  const r = ws.addRow(headers);
  r.eachCell(cell => {
    cell.font = { bold: true, color: { argb: 'FFFFFF' }, size: 10 };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: '2D5F8A' } };
    cell.alignment = { horizontal: 'center' };
  });
}

function addTotalRow(ws, values) {
  const r = ws.addRow(values);
  r.eachCell((cell, ci) => {
    cell.font = { bold: true, color: { argb: COLORS.headerFont } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.totalRowBg } };
    if (ci >= 3) formatCurrencyCell(cell);
  });
}

function styleDataRow(r, idx) {
  const isAlt = idx % 2 === 1;
  r.eachCell(cell => {
    if (isAlt) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.altRow } };
    cell.border = {
      bottom: { style: 'hair', color: { argb: COLORS.borderColor } },
      right:  { style: 'hair', color: { argb: COLORS.borderColor } }
    };
    cell.font = { size: 10 };
  });
}

function formatCurrencyCell(cell) {
  cell.numFmt = '#,##0.00';
  cell.alignment = { horizontal: 'right' };
}

function mergeCellBlock(ws, r1, c1, r2, c2, value, style) {
  ws.mergeCells(r1, c1, r2, c2);
  const row = ws.getRow(r1);
  const cell = row.getCell(c1);
  cell.value = value;
  if (style.font)      cell.font      = style.font;
  if (style.fill)      cell.fill      = style.fill;
  if (style.alignment) cell.alignment = style.alignment;
  row.height = 36;
}

function parseNum(val) {
  if (typeof val === 'number') return val;
  return parseFloat(String(val).replace(/[^0-9.-]/g, '')) || 0;
}

function sumField(arr, field) {
  return (arr || []).reduce((s, r) => s + parseNum(r[field] || r[field.replace(' (₹)','')] || 0), 0);
}

function colLetter(n) {
  let s = '';
  while (n > 0) {
    n--;
    s = String.fromCharCode(65 + (n % 26)) + s;
    n = Math.floor(n / 26);
  }
  return s;
}

module.exports = { generate };
