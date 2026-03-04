/**
 * excelGenerator.js
 * Generates clean formatted Excel from scraped 26AS data
 */
const ExcelJS = require('exceljs');

// ── Styles ─────────────────────────────────────────────────────────────────
const S = {
  HDR_DARK:  '1E3A5F',
  HDR_MID:   '2E5F8A',
  HDR_GOLD:  'C8960C',
  ALT:       'EBF3FB',
  TOTAL:     'FFF9C4',
  RED:       'FFEBEE',
  GREEN:     'E8F5E9',
  WHITE:     'FFFFFFFF',
};

function hdrFont(sz=11,color='FFFFFFFF') { return { name:'Arial', size:sz, bold:true, color:{argb:color} }; }
function bodyFont(sz=10,bold=false,color='FF000000') { return { name:'Arial', size:sz, bold, color:{argb:color} }; }
function fill(hex) { return { type:'pattern', pattern:'solid', fgColor:{argb: hex.startsWith('FF') ? hex : 'FF'+hex } }; }
function ctr(wrap=false) { return { horizontal:'center', vertical:'middle', wrapText:wrap }; }
function lft() { return { horizontal:'left', vertical:'middle' }; }
function rgt() { return { horizontal:'right', vertical:'middle' }; }
function border() {
  const s = { style:'thin', color:{argb:'FFCCCCCC'} };
  return { left:s, right:s, top:s, bottom:s };
}

function applyHdr(row, bg=S.HDR_DARK) {
  row.eachCell(c => {
    c.font = hdrFont();
    c.fill = fill(bg);
    c.alignment = ctr(true);
    c.border = border();
  });
  row.height = 28;
}

function applyBody(row, alt=false, rightCols=[]) {
  const bg = alt ? S.ALT : S.WHITE;
  row.eachCell((c,ci) => {
    c.font = bodyFont();
    c.fill = fill(bg);
    c.alignment = rightCols.includes(ci) ? rgt() : lft();
    c.border = border();
  });
  row.height = 18;
}

function applyTotal(row, rightCols=[]) {
  row.eachCell((c,ci) => {
    c.font = bodyFont(10,true,'FF000000');
    c.fill = fill(S.TOTAL);
    c.alignment = rightCols.includes(ci) ? rgt() : lft();
    c.border = border();
  });
  row.height = 20;
}

function inrFmt(ws, row, cols) {
  cols.forEach(c => {
    const cell = row.getCell(c);
    if (typeof cell.value === 'number') cell.numFmt = '#,##0';
  });
}

// ─────────────────────────────────────────────────────────────────────────────
async function generateExcel(data) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Smart 26AS Tool';
  wb.created = new Date();

  const {
    pan = '', assessee = '', fy = '', assessmentYear = '', updatedOn = '',
    deductors = [], transactions = [], tcs = [], refunds = []
  } = data;

  const totalTDS     = deductors.reduce((s,d) => s + (d.tds||0), 0);
  const totalDeposit = deductors.reduce((s,d) => s + (d.deposited||0), 0);

  // ── Sheet 1: Summary Dashboard ─────────────────────────────────────────────
  const s1 = wb.addWorksheet('Summary Dashboard');
  s1.views = [{ showGridLines: false }];
  s1.columns = [
    { width:6 }, { width:40 }, { width:16 }, { width:22 }, { width:22 }, { width:18 }
  ];

  // Title
  s1.mergeCells('A1:F1');
  const t1 = s1.getCell('A1');
  t1.value = 'FORM 26AS — ANNUAL TAX STATEMENT';
  t1.font = hdrFont(15);
  t1.fill = fill(S.HDR_DARK);
  t1.alignment = ctr();
  s1.getRow(1).height = 38;

  // Sub-header
  s1.mergeCells('A2:F2');
  const sub = s1.getCell('A2');
  sub.value = `PAN: ${pan}   |   Name: ${assessee}   |   FY: ${fy}   |   AY: ${assessmentYear}   |   Data as on: ${updatedOn || new Date().toLocaleDateString('en-IN')}`;
  sub.font = hdrFont(10);
  sub.fill = fill(S.HDR_MID);
  sub.alignment = ctr();
  s1.getRow(2).height = 22;

  // Section break
  s1.mergeCells('A3:F3');
  s1.getRow(3).height = 10;

  // Quick totals banner
  s1.mergeCells('A4:B4');
  const qh1 = s1.getCell('A4');
  qh1.value = `Total Deductors: ${deductors.length}`;
  qh1.font = bodyFont(11, true, 'FF1E3A5F');
  qh1.fill = fill(S.GREEN);
  qh1.alignment = ctr();
  s1.getRow(4).height = 24;

  s1.mergeCells('C4:D4');
  const qh2 = s1.getCell('C4');
  qh2.value = `Total TDS Deducted: ₹${totalTDS.toLocaleString('en-IN')}`;
  qh2.font = bodyFont(11, true, 'FF1E3A5F');
  qh2.fill = fill(S.GREEN);
  qh2.alignment = ctr();

  s1.mergeCells('E4:F4');
  const qh3 = s1.getCell('E4');
  qh3.value = `Total TDS Deposited: ₹${totalDeposit.toLocaleString('en-IN')}`;
  qh3.font = bodyFont(11, true, 'FF1E3A5F');
  qh3.fill = fill(S.GREEN);
  qh3.alignment = ctr();

  // Gap
  s1.mergeCells('A5:F5');
  s1.getRow(5).height = 8;

  // Section-wise summary header
  s1.mergeCells('A6:F6');
  const sh1 = s1.getCell('A6');
  sh1.value = 'SECTION-WISE TDS SUMMARY (PART-I)';
  sh1.font = hdrFont(11, 'FFFFFFFF');
  sh1.fill = fill(S.HDR_GOLD);
  sh1.alignment = ctr();
  s1.getRow(6).height = 22;

  const secHdr = s1.addRow(['Section', 'No. of Transactions', 'Total Amount Paid (₹)', 'Total TDS Deducted (₹)', 'Total TDS Deposited (₹)', 'Variance (₹)']);
  applyHdr(secHdr);

  const bySection = {};
  transactions.forEach(t => {
    if (!bySection[t.section]) bySection[t.section] = { count:0, amount:0, tds:0, deposited:0 };
    bySection[t.section].count++;
    bySection[t.section].amount    += t.amount;
    bySection[t.section].tds       += t.tds;
    bySection[t.section].deposited += t.deposited;
  });

  const secStart = s1.lastRow.number + 1;
  Object.entries(bySection).sort().forEach(([sec,v], i) => {
    const variance = v.tds - v.deposited;
    const r = s1.addRow([sec, v.count, v.amount, v.tds, v.deposited, variance]);
    applyBody(r, i%2===0, [3,4,5,6]);
    if (Math.abs(variance) > 1) r.eachCell(c => { c.fill = fill(S.RED); });
    inrFmt(s1, r, [3,4,5,6]);
    r.height = 18;
  });

  const secEnd = s1.lastRow.number;
  const stRow = s1.addRow(['TOTAL', `=SUM(B${secStart}:B${secEnd})`, `=SUM(C${secStart}:C${secEnd})`, `=SUM(D${secStart}:D${secEnd})`, `=SUM(E${secStart}:E${secEnd})`, `=SUM(F${secStart}:F${secEnd})`]);
  applyTotal(stRow, [2,3,4,5,6]);
  inrFmt(s1, stRow, [3,4,5,6]);

  // Gap
  s1.addRow([]);

  // Deductor-wise summary header
  const dh = s1.addRow([]);
  s1.mergeCells(`A${dh.number}:F${dh.number}`);
  const dht = s1.getCell(`A${dh.number}`);
  dht.value = 'DEDUCTOR-WISE SUMMARY (PART-I)';
  dht.font = hdrFont(11, 'FFFFFFFF');
  dht.fill = fill(S.HDR_GOLD);
  dht.alignment = ctr();
  s1.getRow(dh.number).height = 22;

  const dedHdr = s1.addRow(['Sr.No.', 'Name of Deductor', 'TAN', 'Amount Paid (₹)', 'TDS Deducted (₹)', 'TDS Deposited (₹)']);
  applyHdr(dedHdr);

  const dedStart = s1.lastRow.number + 1;
  deductors.forEach((d,i) => {
    const r = s1.addRow([i+1, d.name, d.tan, d.amount, d.tds, d.deposited]);
    applyBody(r, i%2===0, [4,5,6]);
    inrFmt(s1, r, [4,5,6]);
  });

  const dedEnd = s1.lastRow.number;
  const dtRow = s1.addRow(['', 'GRAND TOTAL', '', `=SUM(D${dedStart}:D${dedEnd})`, `=SUM(E${dedStart}:E${dedEnd})`, `=SUM(F${dedStart}:F${dedEnd})`]);
  applyTotal(dtRow, [4,5,6]);
  inrFmt(s1, dtRow, [4,5,6]);

  s1.views = [{ state:'frozen', ySplit:2, showGridLines:false }];

  // ── Sheet 2: All TDS Transactions ──────────────────────────────────────────
  const s2 = wb.addWorksheet('All TDS Transactions');
  s2.views = [{ showGridLines: false }];
  s2.columns = [
    {width:6}, {width:38}, {width:14}, {width:10}, {width:14}, {width:8}, {width:18}, {width:18}, {width:18}
  ];

  s2.mergeCells('A1:I1');
  const t2 = s2.getCell('A1');
  t2.value = `PART-I: ALL TDS TRANSACTIONS  |  PAN: ${pan}  |  FY: ${fy}  |  AY: ${assessmentYear}`;
  t2.font = hdrFont(12);
  t2.fill = fill(S.HDR_DARK);
  t2.alignment = ctr();
  s2.getRow(1).height = 32;

  const t2h = s2.addRow(['Sr.No.','Name of Deductor','TAN','Section','Transaction Date','Status','Amount Paid (₹)','TDS Deducted (₹)','TDS Deposited (₹)']);
  applyHdr(t2h);

  transactions.forEach((t,i) => {
    const mismatch = Math.abs(t.tds - t.deposited) > 1;
    const r = s2.addRow([i+1, t.deductor, t.tan, t.section, t.txnDate, t.status, t.amount, t.tds, t.deposited]);
    applyBody(r, i%2===0, [7,8,9]);
    if (mismatch) r.eachCell(c => { c.fill = fill(S.RED); });
    inrFmt(s2, r, [7,8,9]);
  });

  const t2End = s2.lastRow.number;
  const t2Tot = s2.addRow(['','TOTAL','','','','',
    `=SUM(G3:G${t2End})`, `=SUM(H3:H${t2End})`, `=SUM(I3:I${t2End})`]);
  applyTotal(t2Tot, [7,8,9]);
  inrFmt(s2, t2Tot, [7,8,9]);

  s2.autoFilter = { from:'A2', to:`I${t2End}` };
  s2.views = [{ state:'frozen', ySplit:2, showGridLines:false }];

  // ── Sheet 3: Deductor-wise Detail ──────────────────────────────────────────
  const s3 = wb.addWorksheet('Deductor-wise Detail');
  s3.views = [{ showGridLines: false }];
  s3.columns = [
    {width:6}, {width:12}, {width:14}, {width:8}, {width:16}, {width:18}, {width:18}, {width:18}
  ];

  s3.mergeCells('A1:H1');
  const t3 = s3.getCell('A1');
  t3.value = `PART-I: DEDUCTOR-WISE DETAIL  |  PAN: ${pan}  |  FY: ${fy}`;
  t3.font = hdrFont(12);
  t3.fill = fill(S.HDR_DARK);
  t3.alignment = ctr();
  s3.getRow(1).height = 32;

  // Group transactions by TAN
  const byTan = {};
  transactions.forEach(t => {
    if (!byTan[t.tan]) byTan[t.tan] = [];
    byTan[t.tan].push(t);
  });

  deductors.forEach((d,di) => {
    // Deductor header row
    const dRow = s3.addRow([]);
    s3.mergeCells(`A${dRow.number}:H${dRow.number}`);
    const dCell = s3.getCell(`A${dRow.number}`);
    dCell.value = `  ${di+1}.  ${d.name}   |   TAN: ${d.tan}   |   Total Amount: ₹${(d.amount||0).toLocaleString('en-IN')}   |   TDS Deducted: ₹${(d.tds||0).toLocaleString('en-IN')}   |   TDS Deposited: ₹${(d.deposited||0).toLocaleString('en-IN')}`;
    dCell.font = hdrFont(10);
    dCell.fill = fill(S.HDR_MID);
    dCell.border = border();
    s3.getRow(dRow.number).height = 20;

    // Sub-header
    const subH = s3.addRow(['Sr.No.','Section','Transaction Date','Status','Remarks','Amount Paid (₹)','TDS Deducted (₹)','TDS Deposited (₹)']);
    applyHdr(subH, '34495E');

    const txns = byTan[d.tan] || [];
    txns.forEach((t,ti) => {
      const mismatch = Math.abs(t.tds - t.deposited) > 1;
      const r = s3.addRow([ti+1, t.section, t.txnDate, t.status, t.status==='-'?'-':t.status, t.amount, t.tds, t.deposited]);
      applyBody(r, ti%2===0, [6,7,8]);
      if (mismatch) r.eachCell(c => { c.fill = fill(S.RED); });
      inrFmt(s3, r, [6,7,8]);
    });

    // Blank separator
    s3.addRow([]);
  });

  // ── Sheet 4: TCS ──────────────────────────────────────────────────────────
  const s4 = wb.addWorksheet('TCS (Part-VI)');
  s4.views = [{ showGridLines: false }];
  s4.columns = [{width:6},{width:38},{width:14},{width:10},{width:14},{width:8},{width:18},{width:18},{width:18}];

  s4.mergeCells('A1:F1');
  const t4 = s4.getCell('A1');
  t4.value = `PART-VI: TAX COLLECTED AT SOURCE  |  PAN: ${pan}  |  FY: ${fy}`;
  t4.font = hdrFont(12);
  t4.fill = fill(S.HDR_DARK);
  t4.alignment = ctr();
  s4.getRow(1).height = 32;

  if (tcs.length > 0) {
    const t4h = s4.addRow(['Sr.No.','Collector Name','TAN','Amount (₹)','TCS Collected (₹)','TCS Deposited (₹)']);
    applyHdr(t4h);
    tcs.forEach((t,i) => {
      const r = s4.addRow([i+1, t.collector||'', t.tan||'', t.amount||0, t.tcs||0, t.deposited||0]);
      applyBody(r, i%2===0, [4,5,6]);
      inrFmt(s4, r, [4,5,6]);
    });
  } else {
    s4.mergeCells('A2:F2');
    const noData = s4.getCell('A2');
    noData.value = 'No TCS transactions found for this Assessment Year.';
    noData.font = bodyFont(10, false, 'FF666666');
    noData.alignment = ctr();
    s4.getRow(2).height = 24;
  }

  // ── Sheet 5: Refunds ──────────────────────────────────────────────────────
  const s5 = wb.addWorksheet('Refunds (Part-VII)');
  s5.views = [{ showGridLines: false }];
  s5.columns = [{width:6},{width:16},{width:14},{width:18},{width:20},{width:18},{width:16}];

  s5.mergeCells('A1:F1');
  const t5 = s5.getCell('A1');
  t5.value = `PART-VII: PAID REFUNDS  |  PAN: ${pan}  |  FY: ${fy}`;
  t5.font = hdrFont(12);
  t5.fill = fill(S.HDR_DARK);
  t5.alignment = ctr();
  s5.getRow(1).height = 32;

  if (refunds.length > 0) {
    const t5h = s5.addRow(['Sr.No.','Assessment Year','Mode','Refund Issued Date','Nature','Amount (₹)','Interest (₹)']);
    applyHdr(t5h);
    refunds.forEach((r,i) => {
      const row = s5.addRow([i+1, r.ay||'', r.mode||'', r.issued||'', r.nature||'', r.amount||0, r.interest||0]);
      applyBody(row, i%2===0, [6,7]);
      inrFmt(s5, row, [6,7]);
    });
  } else {
    s5.mergeCells('A2:F2');
    const noData = s5.getCell('A2');
    noData.value = 'No refunds found for this Assessment Year.';
    noData.font = bodyFont(10, false, 'FF666666');
    noData.alignment = ctr();
    s5.getRow(2).height = 24;
  }

  return await wb.xlsx.writeBuffer();
}

module.exports = { generateExcel };
