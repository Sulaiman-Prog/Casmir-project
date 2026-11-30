// Experiment Layer — the split-testing engine (random assignment) + API.
import express from 'express';
import cookieParser from 'cookie-parser';
import { randomUUID } from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import {
  recordSession, recordEvent, recordDonation,
  variantMetrics, recentDonations, donationsByDay,
} from './db.js';
import { compareConversion } from './stats.js';
import { CAMPAIGN, VARIANTS } from './campaign-config.js';

const __dirname = dirname(fileURLToPath(import.meta.url));
const app = express();
const PORT = process.env.PORT || 3000;

app.use(express.json());
app.use(cookieParser());
app.use(express.static(join(__dirname, 'public')));

// --- A/B assignment middleware: sticky per-visitor via cookie, 50/50 random split ---
function assign(req, res) {
  let sid = req.cookies.sid;
  let variant = req.cookies.variant;
  if (!sid || (variant !== 'A' && variant !== 'B')) {
    sid = randomUUID();
    variant = Math.random() < 0.5 ? 'A' : 'B';
    res.cookie('sid', sid, { maxAge: 1000 * 60 * 60 * 24 * 30, httpOnly: false, sameSite: 'lax' });
    res.cookie('variant', variant, { maxAge: 1000 * 60 * 60 * 24 * 30, httpOnly: false, sameSite: 'lax' });
    recordSession(sid, variant);
    recordEvent(sid, variant, 'view');
  }
  return { sid, variant };
}

// Visitor lands: get assigned variant + the design config for that variant.
app.get('/api/assign', (req, res) => {
  const { sid, variant } = assign(req, res);
  res.json({ sid, variant, campaign: CAMPAIGN, design: VARIANTS[variant] });
});

// Track an interaction event from the campaign page.
app.post('/api/track', (req, res) => {
  const { type } = req.body || {};
  const sid = req.cookies.sid;
  const variant = req.cookies.variant;
  const allowed = ['view', 'cta_click', 'donation_start'];
  if (!sid || !variant || !allowed.includes(type)) return res.status(400).json({ ok: false });
  recordEvent(sid, variant, type);
  res.json({ ok: true });
});

// Submit a donation.
app.post('/api/donate', (req, res) => {
  const sid = req.cookies.sid;
  const variant = req.cookies.variant;
  let { amount, name, message } = req.body || {};
  amount = Number(amount);
  if (!sid || !variant || !Number.isFinite(amount) || amount <= 0) {
    return res.status(400).json({ ok: false, error: 'Invalid donation' });
  }
  const id = recordDonation(sid, variant, amount, name, message);
  res.json({ ok: true, id });
});

// Dashboard data: per-variant metrics + statistical verdict + trend + feed.
app.get('/api/results', (req, res) => {
  const A = variantMetrics('A');
  const B = variantMetrics('B');
  const test = compareConversion(A, B);

  const totalVisitors = A.visitors + B.visitors;
  const totalRaised = A.totalRaised + B.totalRaised;
  const totalDonations = A.conversions + B.conversions;

  res.json({
    campaign: CAMPAIGN,
    variants: {
      A: { ...A, label: VARIANTS.A.shortLabel },
      B: { ...B, label: VARIANTS.B.shortLabel },
    },
    test,
    totals: {
      visitors: totalVisitors,
      raised: totalRaised,
      donations: totalDonations,
      goal: CAMPAIGN.goal,
      overallConversion: totalVisitors ? totalDonations / totalVisitors : 0,
    },
    trend: donationsByDay(),
    recent: recentDonations(8),
  });
});

app.listen(PORT, () => {
  console.log(`\n  GiveU split-testing platform running:`);
  console.log(`   Campaign (donor view):  http://localhost:${PORT}/`);
  console.log(`   Analytics dashboard:    http://localhost:${PORT}/dashboard.html\n`);
});
