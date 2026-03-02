/**
 * Smart 26AS Auto Downloader — Backend Server
 * Developed by Seema Soni | linkedin.com/in/seema-soni/
 *
 * SECURITY: Credentials are NEVER stored. Sessions are ephemeral.
 * All session data is destroyed after file delivery.
 */

require('dotenv').config();

const express   = require('express');
const path      = require('path');
const crypto    = require('crypto');
const rateLimit = require('express-rate-limit');
const helmet    = require('helmet');
const cors      = require('cors');

const automation     = require('./automation');
const excelGenerator = require('./excelGenerator');

const app = express();

// ─── Security Middleware ──────────────────────────────────────────────────────
app.use(helmet({ contentSecurityPolicy: false }));
app.use(cors({ origin: process.env.ALLOWED_ORIGIN || 'http://localhost:3000' }));
app.use(express.json({ limit: '1mb' }));
app.use(express.static(__dirname));

// Rate limiting — prevent brute force
const loginLimiter = rateLimit({
  windowMs: 15 * 60 * 1000,
  max: 10,
  message: { success: false, message: 'Too many attempts. Please try after 15 minutes.' }
});

// ─── In-Memory Session Store (never persisted to disk) ───────────────────────
// Key: sessionId (uuid), Value: { data, createdAt, browserContext }
const sessions = new Map();

function createSession() {
  const sessionId = crypto.randomUUID();
  sessions.set(sessionId, {
    createdAt: Date.now(),
    data: null,
    browserContext: null,
    pan: null
  });
  return sessionId;
}

function getSession(sessionId) {
  const session = sessions.get(sessionId);
  if (!session) return null;
  // Auto-expire after 10 minutes
  if (Date.now() - session.createdAt > 10 * 60 * 1000) {
    destroySession(sessionId);
    return null;
  }
  return session;
}

async function destroySession(sessionId) {
  const session = sessions.get(sessionId);
  if (session && session.browserContext) {
    try { await session.browserContext.close(); } catch(e) { /* ignore */ }
  }
  sessions.delete(sessionId);
}

// Auto-cleanup old sessions every 5 minutes
setInterval(() => {
  const now = Date.now();
  for (const [id, sess] of sessions.entries()) {
    if (now - sess.createdAt > 15 * 60 * 1000) destroySession(id);
  }
}, 5 * 60 * 1000);

// ─── API Routes ───────────────────────────────────────────────────────────────

/**
 * POST /api/start
 * Launches headless browser, logs in, checks for OTP requirement
 */
app.post('/api/start', loginLimiter, async (req, res) => {
  const { loginId, password, ay } = req.body;

  if (!loginId || !password) {
    return res.json({ success: false, message: 'Login ID and password are required.' });
  }

  if (!/^[A-Z]{5}[0-9]{4}[A-Z]{1}$/.test(loginId.toUpperCase()) &&
      loginId.length < 6) {
    return res.json({ success: false, message: 'Invalid PAN or Login ID format.' });
  }

  const sessionId = createSession();

  try {
    const result = await automation.login({
      loginId: loginId.toUpperCase(),
      password,
      sessionId
    });

    const session = sessions.get(sessionId);
    if (session) {
      session.browserContext = result.browserContext;
      session.pan = loginId.toUpperCase();
    }

    res.json({
      success: true,
      sessionId,
      message: 'Login successful'
    });

  } catch(err) {
    await destroySession(sessionId);
    console.error('[Login Error]', err.message);
    res.json({ success: false, message: err.message || 'Login failed. Check credentials.' });
  }
});

/**
 * POST /api/fetch-26as
 * Navigates to 26AS section and scrapes all data
 */
app.post('/api/fetch-26as', async (req, res) => {
  const { sessionId, ay } = req.body;

  const session = getSession(sessionId);
  if (!session) return res.json({ success: false, message: 'Session expired.' });

  try {
    const data = await automation.fetch26AS({
      browserContext: session.browserContext,
      ay
    });

    session.data = data;
    res.json({ success: true, recordCount: data.totalEntries });

  } catch(err) {
    console.error('[Fetch 26AS Error]', err.message);
    res.json({ success: false, message: err.message || 'Failed to retrieve 26AS data.' });
  }
});

/**
 * POST /api/generate-excel
 * Generates Excel file from scraped data, streams it back, destroys session
 */
app.post('/api/generate-excel', async (req, res) => {
  const { sessionId, ay, pan } = req.body;

  const session = getSession(sessionId);
  if (!session || !session.data) {
    return res.status(400).json({ success: false, message: 'Session expired or no data.' });
  }

  try {
    const buffer = await excelGenerator.generate(session.data, { ay, pan });

    const ayFile = ay.replace('-', '_');
    const filename = `26AS_${pan}_${ayFile}.xlsx`;

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.setHeader('Content-Length', buffer.length);
    res.send(buffer);

    // Destroy session AFTER response is sent
    setImmediate(() => destroySession(sessionId));

  } catch(err) {
    console.error('[Excel Error]', err.message);
    res.status(500).json({ success: false, message: 'Excel generation failed.' });
  }
});

// ─── Start Server ─────────────────────────────────────────────────────────────
const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`\n🚀 Smart 26AS Downloader running at http://localhost:${PORT}`);
  console.log(`🔒 Sessions: in-memory only, auto-expire in 10 min\n`);
});

module.exports = app;
