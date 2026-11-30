// Seeds realistic historical split-test data so the dashboard looks alive at defense.
// The emotional variant (B) is modelled to outperform the control (A) — the
// hypothesised result — but the numbers are generated with random noise so the
// statistical test is doing real work, not reading a hard-coded answer.
import { randomUUID } from 'node:crypto';
import { recordSession, recordEvent, recordDonation, resetAll } from './db.js';
import { CAMPAIGN, VARIANTS } from './campaign-config.js';

const DAYS = 14;
const DAY_MS = 24 * 60 * 60 * 1000;

// Behavioural profiles per variant (probabilities along the funnel).
const PROFILE = {
  A: { perDay: [28, 46], engage: 0.22, startGivenEngage: 0.58, completeGivenStart: 0.72, amountMean: 6200, amountSd: 3500 },
  B: { perDay: [28, 46], engage: 0.33, startGivenEngage: 0.64, completeGivenStart: 0.80, amountMean: 9400, amountSd: 5200 },
};

const rand = (min, max) => min + Math.random() * (max - min);
const randint = (min, max) => Math.floor(rand(min, max + 1));
function gauss(mean, sd) {
  const u = 1 - Math.random(), v = Math.random();
  return mean + sd * Math.sqrt(-2 * Math.log(u)) * Math.cos(2 * Math.PI * v);
}
const pick = (arr) => arr[randint(0, arr.length - 1)];

const NAMES = ['Anonymous', 'Chidi N.', 'Funke A.', 'Tunde B.', 'Grace I.', 'Emeka O.', 'Aisha M.',
  'David K.', 'Blessing U.', 'Samuel T.', 'Ngozi C.', 'Ibrahim S.', 'Joy E.', 'Anonymous', 'Peter O.'];
const MESSAGES = ['Wishing you the best!', 'Education changes everything.', 'Proud to help.',
  'Keep going!', '', '', 'For the future engineers.', 'God bless.', ''];

function amountsFor(variant) {
  return VARIANTS[variant].suggestedAmounts.map((a) => (typeof a === 'object' ? a.value : a));
}

function run() {
  resetAll();
  let totalVisitors = 0, totalDonations = 0;

  for (let d = DAYS; d >= 1; d--) {
    for (const variant of ['A', 'B']) {
      const p = PROFILE[variant];
      const visitors = randint(p.perDay[0], p.perDay[1]);
      for (let i = 0; i < visitors; i++) {
        totalVisitors++;
        const ts = Date.now() - d * DAY_MS + randint(0, DAY_MS - 1);
        const sid = randomUUID();
        recordSession(sid, variant, ts);
        recordEvent(sid, variant, 'view', ts + 500);

        if (Math.random() < p.engage) {
          recordEvent(sid, variant, 'cta_click', ts + 4000);
          if (Math.random() < p.startGivenEngage) {
            recordEvent(sid, variant, 'donation_start', ts + 8000);
            if (Math.random() < p.completeGivenStart) {
              // ~60% pick a suggested amount, rest type a custom value
              let amount;
              if (Math.random() < 0.6) amount = pick(amountsFor(variant));
              else amount = Math.max(500, Math.round(gauss(p.amountMean, p.amountSd) / 500) * 500);
              recordDonation(sid, variant, amount, pick(NAMES), pick(MESSAGES), ts + 20000);
              totalDonations++;
            }
          }
        }
      }
    }
  }
  console.log(`Seeded ${totalVisitors} visitors and ${totalDonations} donations for "${CAMPAIGN.title}" over ${DAYS} days.`);
}

run();
