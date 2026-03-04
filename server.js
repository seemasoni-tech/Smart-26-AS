const express    = require('express');
const cors       = require('cors');
const helmet     = require('helmet');
const rateLimit  = require('express-rate-limit');
const { run }    = require('./automation');
const { generateExcel } = require('./excelGenerator');

const app = express();
app.use(cors());
app.use(helmet({ contentSecurityPolicy: false }));
app.use(express.json());
app.use(express.static(__dirname));

// Rate limit: max 10 requests per 15 min per IP
app.use('/api/', rateLimit({ windowMs: 15*60*1000, max: 10,
  message: { success:false, message:'Too many requests. Please wait 15 minutes.' }
}));

// In-memory session store (auto-cleared after 10 min)
const sessions = new Map();
setInterval(() => {
  const now = Date.now();
  for (const [id, s] of sessions) {
    if (now - s.createdAt > 10*60*1000) sessions.delete(id);
  }
}, 60000);

// ── API: Start extraction ───────────────────────────────────────────────────
app.post('/api/extract', async (req, res) => {
  const { loginId, password, ay } = req.body;

  if (!loginId || !password || !ay) {
    return res.json({ success:false, message:'Please fill all fields.' });
  }
  if (!/^[A-Z]{5}[0-9]{4}[A-Z]$/i.test(loginId.trim()) && loginId.trim().length < 6) {
    return res.json({ success:false, message:'Please enter a valid PAN or User ID.' });
  }
  if (password.length < 4) {
    return res.json({ success:false, message:'Password too short.' });
  }

  console.log(`\n[REQUEST] PAN:${loginId.toUpperCase()} AY:${ay} Time:${new Date().toLocaleTimeString('en-IN')}`);

  try {
    // Run the full automation
    const result = await run({
      loginId: loginId.trim().toUpperCase(),
      password: password.trim(),
      ay: ay.trim()
    });

    if (!result.success || !result.data) {
      return res.json({ success:false, message:'Could not fetch 26AS data. Please try again.' });
    }

    // Generate Excel
    const excelBuffer = await generateExcel(result.data);

    const pan = (result.data.pan || loginId).toUpperCase();
    const filename = `26AS_${pan}_AY${ay.replace('-','')}.xlsx`;

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.setHeader('X-Pan', pan);
    res.setHeader('X-Entries', result.data.totalEntries || 0);
    res.send(Buffer.from(excelBuffer));

    console.log(`[DONE] ${pan} AY:${ay} Entries:${result.data.totalEntries} TDS:₹${result.data.totalTDS.toLocaleString('en-IN')}`);

  } catch(err) {
    console.error('[ERROR]', err.message);
    let msg = err.message || 'Something went wrong. Please try again.';
    // User-friendly messages
    if (msg.includes('Invalid credentials')) msg = 'Invalid PAN / User ID or Password. Please check and try again.';
    if (msg.includes('locked'))  msg = 'Your account appears to be locked. Please unlock it on the portal first.';
    if (msg.includes('timeout')) msg = 'Portal took too long to respond. Please try again in a few minutes.';
    if (msg.includes('net::')) msg = 'Network error. Please check your internet connection.';
    res.json({ success:false, message: msg });
  }
});

// ── Health check ────────────────────────────────────────────────────────────
app.get('/health', (req, res) => res.json({ status:'ok', time: new Date().toISOString() }));

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`\n🚀 Smart 26AS Tool running on port ${PORT}`);
  console.log(`   No credentials stored. Sessions auto-destroyed.\n`);
});
