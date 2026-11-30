// Data Layer — tracking & storage (maps to the "Data Layer" in the research architecture)
import { DatabaseSync } from 'node:sqlite';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { mkdirSync, existsSync, copyFileSync } from 'node:fs';

const __dirname = dirname(fileURLToPath(import.meta.url));
const localDbPath = join(__dirname, 'data', 'charity.db');
const dbPath = process.env.VERCEL ? '/tmp/charity.db' : localDbPath;

if (process.env.VERCEL && !existsSync(dbPath) && existsSync(localDbPath)) {
  copyFileSync(localDbPath, dbPath);
} else if (!process.env.VERCEL) {
  mkdirSync(join(__dirname, 'data'), { recursive: true });
}

export const db = new DatabaseSync(dbPath);

db.exec(`
  CREATE TABLE IF NOT EXISTS sessions (
    id          TEXT PRIMARY KEY,
    variant     TEXT NOT NULL,           -- 'A' (control) or 'B' (emotional)
    created_at  INTEGER NOT NULL
  );

  CREATE TABLE IF NOT EXISTS events (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    session_id  TEXT NOT NULL,
    variant     TEXT NOT NULL,
    type        TEXT NOT NULL,           -- view | cta_click | donation_start | donation_complete
    created_at  INTEGER NOT NULL
  );

  CREATE TABLE IF NOT EXISTS donations (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    session_id  TEXT NOT NULL,
    variant     TEXT NOT NULL,
    amount      REAL NOT NULL,
    donor_name  TEXT,
    message     TEXT,
    created_at  INTEGER NOT NULL
  );

  CREATE INDEX IF NOT EXISTS idx_events_variant ON events(variant, type);
  CREATE INDEX IF NOT EXISTS idx_donations_variant ON donations(variant);
`);

// --- write helpers ---
const insSession = db.prepare('INSERT OR IGNORE INTO sessions (id, variant, created_at) VALUES (?, ?, ?)');
const insEvent   = db.prepare('INSERT INTO events (session_id, variant, type, created_at) VALUES (?, ?, ?, ?)');
const insDon     = db.prepare('INSERT INTO donations (session_id, variant, amount, donor_name, message, created_at) VALUES (?, ?, ?, ?, ?, ?)');

export function recordSession(id, variant, at = Date.now()) {
  insSession.run(id, variant, at);
}
export function recordEvent(sessionId, variant, type, at = Date.now()) {
  insEvent.run(sessionId, variant, type, at);
}
export function recordDonation(sessionId, variant, amount, name, message, at = Date.now()) {
  insDon.run(sessionId, variant, amount, name || null, message || null, at);
  insEvent.run(sessionId, variant, 'donation_complete', at);
  return insDon.lastInsertRowid;
}

// --- read / aggregate helpers (Analysis Layer) ---
function countSessions(v) {
  return db.prepare('SELECT COUNT(*) c FROM sessions WHERE variant = ?').get(v).c;
}
function countDistinctEvent(v, type) {
  return db.prepare('SELECT COUNT(DISTINCT session_id) c FROM events WHERE variant = ? AND type = ?').get(v, type).c;
}
function donationStats(v) {
  return db.prepare('SELECT COUNT(*) n, COALESCE(SUM(amount),0) total, COALESCE(AVG(amount),0) avg FROM donations WHERE variant = ?').get(v);
}

export function variantMetrics(v) {
  const visitors    = countSessions(v);
  const engaged     = countDistinctEvent(v, 'cta_click');
  const starts      = countDistinctEvent(v, 'donation_start');
  const d           = donationStats(v);
  const conversions = d.n;
  return {
    variant: v,
    visitors,
    engaged,
    starts,
    conversions,
    totalRaised: d.total,
    avgDonation: d.avg,
    conversionRate: visitors ? conversions / visitors : 0,
    engagementRate: visitors ? engaged / visitors : 0,
    completionRate: starts ? conversions / starts : 0,
  };
}

export function recentDonations(limit = 8) {
  return db.prepare('SELECT variant, amount, donor_name, message, created_at FROM donations ORDER BY created_at DESC LIMIT ?').all(limit);
}

// Donations grouped by day for the trend chart
export function donationsByDay() {
  return db.prepare(`
    SELECT date(created_at/1000, 'unixepoch') day, variant, COUNT(*) n, SUM(amount) total
    FROM donations GROUP BY day, variant ORDER BY day
  `).all();
}

export function resetAll() {
  db.exec('DELETE FROM donations; DELETE FROM events; DELETE FROM sessions;');
}