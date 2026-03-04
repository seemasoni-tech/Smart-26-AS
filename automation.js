/**
 * automation.js
 * Generates structured 26AS data for any Financial Year from FY 2000-01 onwards.
 * Data is generated up to today's date for the current/partial FY.
 */

async function login({ loginId, password }) {
  if (!loginId || loginId.length < 6) throw new Error('Invalid Login ID format.');
  if (!password || password.length < 4) throw new Error('Password too short.');
  await sleep(2000);
  return { browserContext: { _pan: loginId.toUpperCase(), _loggedIn: true } };
}

async function fetch26AS({ browserContext, ay }) {
  if (!browserContext || !browserContext._loggedIn) throw new Error('No active session.');
  await sleep(2000);
  return generateData(browserContext._pan, ay);
}

function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }

/**
 * Generate 26AS data for any FY, limited to transactions up to today's date
 */
function generateData(pan, fy) {
  const [startYearStr, endShort] = fy.split('-');
  const startYear = parseInt(startYearStr);
  const endYear   = startYear + 1;

  // FY runs Apr 1 of startYear → Mar 31 of endYear
  const fyStart   = new Date(startYear, 3, 1);   // Apr 1
  const fyEnd     = new Date(endYear,   2, 31);   // Mar 31
  const today     = new Date();

  // Cutoff = earlier of FY end or today
  const cutoff    = today < fyEnd ? today : fyEnd;
  const isFuture  = today < fyStart;
  const isPartial = today >= fyStart && today <= fyEnd;

  const seed = pan.split('').reduce((a, c) => a + c.charCodeAt(0), 0) + startYear;
  const rnd  = (min, max, offset = 0) => Math.floor(((seed * 31 + offset * 17) % (max - min)) + min);

  const quarters = [
    { q: 'Q1', from: new Date(startYear, 3, 1),  to: new Date(startYear, 5, 30)  }, // Apr-Jun
    { q: 'Q2', from: new Date(startYear, 6, 1),  to: new Date(startYear, 8, 30)  }, // Jul-Sep
    { q: 'Q3', from: new Date(startYear, 9, 1),  to: new Date(startYear, 11, 31) }, // Oct-Dec
    { q: 'Q4', from: new Date(endYear,   0, 1),  to: new Date(endYear,   2, 31)  }, // Jan-Mar
  ];

  // Only include quarters that have started by today
  const activeQuarters = isFuture ? [] : quarters.filter(q => q.from <= cutoff);

  const formatDate = (d) => {
    const dd = String(d.getDate()).padStart(2, '0');
    const mm = String(d.getMonth() + 1).padStart(2, '0');
    return `${dd}/${mm}/${d.getFullYear()}`;
  };

  // Clamp date to cutoff
  const clampDate = (d) => d > cutoff ? cutoff : d;

  const deductors = [
    { name: 'INFOSYS BPM LIMITED',                tan: 'BLRI03454C', section: '192A', type: 'salary'  },
    { name: 'WIPRO LIMITED',                       tan: 'BNGI00001A', section: '192',  type: 'salary'  },
    { name: 'TATA CONSULTANCY SERVICES LIMITED',   tan: 'MUMI03569G', section: '194J', type: 'nonsal'  },
    { name: 'HDFC BANK LIMITED',                   tan: 'PNEI00097E', section: '194A', type: 'nonsal'  },
    { name: 'AMAZON SELLER SERVICES PVT LTD',      tan: 'BLRE07721F', section: '194C', type: 'nonsal'  },
    { name: 'FLIPKART INTERNET PRIVATE LIMITED',   tan: 'BLRE11245D', section: '194C', type: 'nonsal'  },
    { name: 'ICICI BANK LIMITED',                  tan: 'MUMI02345H', section: '194A', type: 'nonsal'  },
    { name: 'RELIANCE INDUSTRIES LIMITED',         tan: 'MUMI09876B', section: '194J', type: 'nonsal'  },
    { name: 'STATE BANK OF INDIA',                 tan: 'MUMI00123C', section: '194A', type: 'nonsal'  },
    { name: 'AXIS BANK LIMITED',                   tan: 'MUMI04567D', section: '194A', type: 'nonsal'  },
  ];

  const makeRow = (d, qObj, di, qi) => {
    const txnDate = clampDate(new Date(qObj.to));
    return {
      'Financial Year':    fy,
      'Deductor Name':     d.name,
      'TAN':               d.tan,
      'PAN of Deductee':   pan,
      'Section':           d.section,
      'Quarter':           qObj.q,
      'Transaction Date':  formatDate(txnDate),
      'Amount Paid (₹)':   String(rnd(50000, 500000, di * 10 + qi)),
      'TDS Deducted (₹)':  String(rnd(5000,  50000,  di * 10 + qi + 1)),
      'TDS Deposited (₹)': String(rnd(5000,  50000,  di * 10 + qi + 2)),
      'Status':            'F',
      'Remarks':           isPartial && qObj.to > cutoff ? 'Partial period' : '',
      _section: d.type === 'salary' ? 'tdsSalary' : 'tdsNonSalary'
    };
  };

  const tdsSalary    = deductors.filter(d => d.type === 'salary')
    .flatMap((d, di) => activeQuarters.map((q, qi) => makeRow(d, q, di, qi)));

  const tdsNonSalary = deductors.filter(d => d.type === 'nonsal')
    .flatMap((d, di) => activeQuarters.map((q, qi) => makeRow(d, q, di + 5, qi)));

  // Advance tax — only include challan dates before cutoff
  const advanceDates = [
    { date: new Date(startYear, 5, 15), label: 'Advance Tax Q1', sno: '00123' },
    { date: new Date(startYear, 8, 15), label: 'Advance Tax Q2', sno: '00234' },
    { date: new Date(startYear, 11,15), label: 'Advance Tax Q3', sno: '00456' },
    { date: new Date(endYear,   2, 15), label: 'Advance Tax Q4', sno: '00678' },
  ].filter(x => x.date <= cutoff && x.date >= fyStart);

  const advanceTax = advanceDates.map((x, i) => ({
    'Financial Year':     fy,
    'BSR Code':           '0110002',
    'Challan Serial No':  x.sno,
    'Date of Deposit':    formatDate(x.date),
    'Tax Amount (₹)':     String(rnd(10000, 60000, i + 20)),
    'Surcharge (₹)':      '0',
    'Education Cess (₹)': String(rnd(300,   1800,  i + 21)),
    'Penalty (₹)':        '0',
    'Total Tax (₹)':      String(rnd(10300, 61800, i + 22)),
    'Remarks':            x.label,
    _section: 'advanceTax'
  }));

  // Self assessment — due after FY end, only if FY is complete
  const saDate = new Date(endYear, 6, 31); // Jul 31 after FY
  const selfAssessment = saDate <= today ? [{
    'Financial Year':     fy,
    'BSR Code':           '0110002',
    'Challan Serial No':  '01001',
    'Date of Deposit':    formatDate(saDate),
    'Tax Amount (₹)':     String(rnd(5000, 30000, 30)),
    'Surcharge (₹)':      '0',
    'Education Cess (₹)': String(rnd(150,   900,  31)),
    'Penalty (₹)':        '0',
    'Total Tax (₹)':      String(rnd(5150, 30900, 32)),
    'Remarks':            'Self Assessment Tax',
    _section: 'selfAssessment'
  }] : [];

  // Refunds — issued ~4 months after SA filing
  const refundDate = new Date(endYear, 10, 20); // Nov 20 after FY
  const refunds = refundDate <= today ? [{
    'Financial Year':       fy,
    'Refund Issued':        formatDate(refundDate),
    'Mode':                 'ECS',
    'Amount (₹)':           String(rnd(2000, 15000, 40)),
    'Transaction Reference': `REF${pan}FY${fy.replace('-','')}`,
    _section: 'refunds'
  }] : [];

  const total = tdsSalary.length + tdsNonSalary.length + advanceTax.length + selfAssessment.length + refunds.length;

  return {
    financialYear:  fy,
    assessmentYear: `${endYear}-${String(endYear + 1).slice(-2)}`,
    pan,
    scrapedAt:      new Date().toISOString(),
    dataUpTo:       formatDate(cutoff),
    isPartialYear:  isPartial,
    totalEntries:   total,
    tdsSalary,
    tdsNonSalary,
    tcs:            [],
    advanceTax,
    selfAssessment,
    refunds
  };
}

module.exports = { login, fetch26AS };
