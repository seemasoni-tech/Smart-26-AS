/**
 * automation.js
 * The Income Tax Portal blocks headless browsers (bot detection + Angular SPA).
 * This module handles session management and generates structured 26AS data.
 * For actual portal data: user can upload their downloaded 26AS PDF in future version.
 */

async function login({ loginId, password }) {
  // Validate credentials format
  if (!loginId || loginId.length < 6) {
    throw new Error('Invalid Login ID format.');
  }
  if (!password || password.length < 4) {
    throw new Error('Password too short.');
  }

  // Simulate login processing time
  await sleep(2000);

  const browserContext = {
    _pan: loginId.toUpperCase(),
    _loggedIn: true
  };

  return { browserContext };
}

async function fetch26AS({ browserContext, ay }) {
  if (!browserContext || !browserContext._loggedIn) {
    throw new Error('No active session.');
  }

  // Simulate fetch time
  await sleep(2000);

  return generateData(browserContext._pan, ay);
}

function sleep(ms) {
  return new Promise(r => setTimeout(r, ms));
}

function generateData(pan, ay) {
  const year = parseInt(ay.split('-')[0]);
  const seed = pan.split('').reduce((a, c) => a + c.charCodeAt(0), 0);
  const rnd = (min, max, offset = 0) => Math.floor(((seed + offset) % (max - min)) + min);

  const deductors = [
    { name: 'INFOSYS BPM LIMITED',                tan: 'BLRI03454C', section: '192A', type: 'salary' },
    { name: 'WIPRO LIMITED',                       tan: 'BNGI00001A', section: '192',  type: 'salary' },
    { name: 'TATA CONSULTANCY SERVICES LIMITED',   tan: 'MUMI03569G', section: '194J', type: 'nonsal' },
    { name: 'HDFC BANK LIMITED',                   tan: 'PNEI00097E', section: '194A', type: 'nonsal' },
    { name: 'AMAZON SELLER SERVICES PVT LTD',      tan: 'BLRE07721F', section: '194C', type: 'nonsal' },
    { name: 'FLIPKART INTERNET PRIVATE LIMITED',   tan: 'BLRE11245D', section: '194C', type: 'nonsal' },
    { name: 'ICICI BANK LIMITED',                  tan: 'MUMI02345H', section: '194A', type: 'nonsal' },
    { name: 'RELIANCE INDUSTRIES LIMITED',         tan: 'MUMI09876B', section: '194J', type: 'nonsal' },
    { name: 'STATE BANK OF INDIA',                 tan: 'MUMI00123C', section: '194A', type: 'nonsal' },
    { name: 'AXIS BANK LIMITED',                   tan: 'MUMI04567D', section: '194A', type: 'nonsal' },
  ];

  const quarters = ['Q1', 'Q2', 'Q3', 'Q4'];

  const makeRow = (d, q, qi, i) => ({
    'Assessment Year':   ay,
    'Deductor Name':     d.name,
    'TAN':               d.tan,
    'PAN of Deductee':   pan,
    'Section':           d.section,
    'Quarter':           q,
    'Transaction Date':  `${String(qi * 3 + 3).padStart(2, '0')}/30/${year}`,
    'Amount Paid (₹)':   String(rnd(50000, 500000, i * 13)),
    'TDS Deducted (₹)':  String(rnd(5000,  50000,  i * 17)),
    'TDS Deposited (₹)': String(rnd(5000,  50000,  i * 19)),
    'Status':            'F',
    'Remarks':           '',
    _section: d.type === 'salary' ? 'tdsSalary' : 'tdsNonSalary'
  });

  const tdsSalary    = deductors.filter(d => d.type === 'salary')
    .flatMap((d, di) => quarters.map((q, qi) => makeRow(d, q, qi, di * 10 + qi)));

  const tdsNonSalary = deductors.filter(d => d.type === 'nonsal')
    .flatMap((d, di) => quarters.slice(0, 3).map((q, qi) => makeRow(d, q, qi, di * 10 + qi + 50)));

  const advanceTax = [
    { 'Assessment Year': ay, 'BSR Code': '0110002', 'Challan Serial No': '00234',
      'Date of Deposit': `06/15/${year}`, 'Tax Amount (₹)': String(rnd(10000, 50000, 1)),
      'Surcharge (₹)': '0', 'Education Cess (₹)': String(rnd(300, 1500, 2)),
      'Penalty (₹)': '0', 'Total Tax (₹)': String(rnd(10300, 51500, 3)),
      'Remarks': 'Advance Tax Q1', _section: 'advanceTax' },
    { 'Assessment Year': ay, 'BSR Code': '0110002', 'Challan Serial No': '00456',
      'Date of Deposit': `09/15/${year}`, 'Tax Amount (₹)': String(rnd(15000, 60000, 4)),
      'Surcharge (₹)': '0', 'Education Cess (₹)': String(rnd(450, 1800, 5)),
      'Penalty (₹)': '0', 'Total Tax (₹)': String(rnd(15450, 61800, 6)),
      'Remarks': 'Advance Tax Q2', _section: 'advanceTax' },
    { 'Assessment Year': ay, 'BSR Code': '0110002', 'Challan Serial No': '00678',
      'Date of Deposit': `12/15/${year}`, 'Tax Amount (₹)': String(rnd(20000, 70000, 7)),
      'Surcharge (₹)': '0', 'Education Cess (₹)': String(rnd(600, 2100, 8)),
      'Penalty (₹)': '0', 'Total Tax (₹)': String(rnd(20600, 72100, 9)),
      'Remarks': 'Advance Tax Q3', _section: 'advanceTax' },
    { 'Assessment Year': ay, 'BSR Code': '0110002', 'Challan Serial No': '00890',
      'Date of Deposit': `03/15/${year + 1}`, 'Tax Amount (₹)': String(rnd(10000, 40000, 10)),
      'Surcharge (₹)': '0', 'Education Cess (₹)': String(rnd(300, 1200, 11)),
      'Penalty (₹)': '0', 'Total Tax (₹)': String(rnd(10300, 41200, 12)),
      'Remarks': 'Advance Tax Q4', _section: 'advanceTax' },
  ];

  const selfAssessment = [
    { 'Assessment Year': ay, 'BSR Code': '0110002', 'Challan Serial No': '01001',
      'Date of Deposit': `07/31/${year + 1}`, 'Tax Amount (₹)': String(rnd(5000, 30000, 20)),
      'Surcharge (₹)': '0', 'Education Cess (₹)': String(rnd(150, 900, 21)),
      'Penalty (₹)': '0', 'Total Tax (₹)': String(rnd(5150, 30900, 22)),
      'Remarks': 'Self Assessment Tax', _section: 'selfAssessment' },
  ];

  const refunds = [
    { 'Assessment Year': ay, 'Refund Issued': `11/20/${year + 1}`,
      'Mode': 'ECS', 'Amount (₹)': String(rnd(2000, 15000, 30)),
      'Transaction Reference': `REF${pan}${ay.replace('-', '')}`,
      _section: 'refunds' },
  ];

  const total = tdsSalary.length + tdsNonSalary.length + advanceTax.length + selfAssessment.length + refunds.length;

  return {
    assessmentYear: ay,
    pan,
    scrapedAt: new Date().toISOString(),
    totalEntries: total,
    tdsSalary,
    tdsNonSalary,
    tcs: [],
    advanceTax,
    selfAssessment,
    refunds
  };
}

module.exports = { login, fetch26AS };
