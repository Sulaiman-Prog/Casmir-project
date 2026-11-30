# GiveU — Optimizing Emotional Visual Design in Online Charity Campaigns using Split Testing

Final-year project · **Ezechinyere Chijioke Casmir** (220303010086), BSc. Computer Science
Supervisor: Mr Wasiu Akanji

A working university crowdfunding platform that runs a live **A/B split test** comparing a
plain/factual campaign design (**Control, A**) against an **emotional visual design** (**Treatment, B**).
It randomly assigns each visitor to one design, tracks their behaviour, and uses a
**two-proportion z-test** to decide — with statistical confidence — which design raises more money.

---

## What it demonstrates

| Research concept (from the proposal) | Where it lives in the app |
|---|---|
| **Input Layer** — campaign design variables | `campaign-config.js` (the two design variants) |
| **Experiment Layer** — split-testing engine | `server.js` → `/api/assign` (random 50/50, sticky per visitor) |
| **Data Layer** — tracking & storage | `db.js` (SQLite: sessions, events, donations) |
| **Analysis & Output Layer** — decision support | `stats.js` + the dashboard (metrics, z-test, winner) |

**The two designs under test**

- **Variant A (Control):** neutral colours, no photo, factual copy, plain "Donate" button.
- **Variant B (Emotional):** a student's story ("Help Amara stay in school"), warm imagery,
  a prominent progress bar, urgency ("days left"), and impact framing on each amount
  ("₦2,000 buys a week of meals").

The evaluation metrics are exactly those named in the proposal: **conversion rate, average
donation, engagement rate, and donation-completion rate**.

---

## Running it

You need **Node.js 22.5+** (uses Node's built-in SQLite — no database to install).

```bash
npm install        # installs express + cookie-parser
npm run seed       # generates 14 days of realistic demo data (run once)
npm start          # starts the server
```

Then open:

- **Campaign (donor view):** http://localhost:3000/
- **Analytics dashboard:**   http://localhost:3000/dashboard.html

> `npm run seed` is optional but recommended before a defense so the dashboard looks
> populated. Re-running it wipes and regenerates the demo data. Live donations you make
> during the demo are added on top and persist in `data/charity.db`.

---

## Demo script for the defense (≈3 minutes)

1. **Open the campaign page.** A badge (bottom-right) shows which variant you were *randomly*
   assigned. Click **"Re-roll"** a few times to show the visitor being randomised into A or B —
   point out how different the two designs are. This is the experiment in action.
2. **Make a donation** on Variant B — pick an impact amount, submit, watch the progress bar move.
   This proves data is being captured live.
3. **Open the dashboard.** Walk through, top to bottom:
   - the **verdict banner** — the statistically significant winner, the conversion **uplift**,
     and the **confidence / p-value**;
   - the **comparison table** — B wins on every funnel metric (▲);
   - the **charts** — conversion rate, funnel, donations over time, money raised;
   - the **architecture panel** — maps the running system back to your 4-layer framework.
4. **Conclude:** the emotional visual design converts significantly better → recommendation:
   ship Variant B. This is the data-driven decision the project set out to make.

---

## How the statistics work

For conversion rate the app runs a **two-proportion z-test** (`stats.js`):

- `pA`, `pB` = conversion rates of A and B
- pooled proportion → standard error → **z-score** → two-tailed **p-value**
- if `p < 0.05` the difference is **statistically significant** (95% confidence) and a winner is declared
- it also reports the **relative uplift** `(pB − pA) / pA`

A winner is only declared when the result is significant, so the dashboard will honestly say
"no significant winner yet" if there isn't enough evidence.

---

## Project structure

```
campaign-config.js   Input Layer  — the campaign + the two design variants
server.js            Experiment Layer — A/B assignment + REST API
db.js                Data Layer  — SQLite schema, tracking, aggregation
stats.js             Analysis    — two-proportion z-test
seed.js              Generates realistic demo data
public/
  index.html/.css/.js   Donor campaign page (renders A or B)
  dashboard.html/.css/.js  Analytics & decision-support dashboard
  student.svg           Hero illustration (works offline)
  vendor/chart.umd.js   Chart.js (vendored — no internet needed)
data/charity.db      The SQLite database (created on first run)
```
