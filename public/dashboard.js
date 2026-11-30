// Analysis & decision-support dashboard.
const $ = (s, r = document) => r.querySelector(s);
const naira = (n) => '₦' + Math.round(n).toLocaleString('en-NG');
const pct = (n) => (n * 100).toFixed(1) + '%';
const COLORS = { A: '#94a3b8', B: '#e11d48' };
const charts = {};

async function load() {
  const data = await fetch('/api/results').then((r) => r.json());
  $('#campaign-title').textContent = `Split Test: ${data.campaign.title}`;
  renderVerdict(data);
  renderKpis(data);
  renderTable(data);
  renderCharts(data);
  renderFeed(data);
}

function renderVerdict(d) {
  const { test, variants } = d;
  const el = $('#verdict');
  if (!test.winner) {
    el.classList.add('inconclusive');
    el.innerHTML = `
      <div class="v-main">
        <span class="tag">Result</span>
        <h2>No statistically significant winner yet</h2>
        <p>${test.enoughData ? 'The difference between the two designs is within the margin of chance.' : 'Collect more visitors per variant (30+) for a reliable verdict.'}</p>
      </div>
      <div class="v-stat"><div class="num">${pct(test.pA)}</div><div class="lab">Control A conv.</div></div>
      <div class="v-stat"><div class="num">${pct(test.pB)}</div><div class="lab">Emotional B conv.</div></div>`;
    return;
  }
  el.classList.remove('inconclusive');
  const winLabel = test.winner === 'B' ? 'Emotional visual design (B)' : 'Control design (A)';
  const upliftTxt = (test.uplift >= 0 ? '+' : '') + (test.uplift * 100).toFixed(1) + '%';
  el.innerHTML = `
    <div class="v-main">
      <span class="tag">✓ Statistically significant winner</span>
      <h2>${winLabel} wins</h2>
      <p>The ${test.winner === 'B' ? 'emotional' : 'control'} design converts visitors into donors significantly better. Recommendation: ship variant ${test.winner}.</p>
    </div>
    <div class="v-stat"><div class="num">${upliftTxt}</div><div class="lab">Conversion uplift</div></div>
    <div class="v-stat"><div class="num">${test.confidence > 99.9 ? '>99.9' : test.confidence.toFixed(1)}%</div><div class="lab">Confidence (p=${test.pValue < 0.001 ? '<0.001' : test.pValue.toFixed(3)})</div></div>`;
}

function renderKpis(d) {
  const t = d.totals;
  const fundedPct = Math.min(100, (t.raised / t.goal) * 100);
  $('#kpi-row').innerHTML = [
    { lab: 'Total visitors', num: t.visitors.toLocaleString(), sub: 'across both variants' },
    { lab: 'Total raised', num: naira(t.raised), sub: `${fundedPct.toFixed(0)}% of ${naira(t.goal)} goal` },
    { lab: 'Donations', num: t.donations.toLocaleString(), sub: 'completed gifts' },
    { lab: 'Overall conversion', num: pct(t.overallConversion), sub: 'visitors → donors' },
  ].map((k) => `<div class="kpi"><div class="lab">${k.lab}</div><div class="num">${k.num}</div><div class="sub">${k.sub}</div></div>`).join('');
}

function renderTable(d) {
  const A = d.variants.A, B = d.variants.B;
  // For each row: value formatter + which side is better (higher is better for all here)
  const rows = [
    ['Visitors', A.visitors, B.visitors, (v) => v.toLocaleString(), false],
    ['Engagement rate', A.engagementRate, B.engagementRate, pct, true],
    ['Donations', A.conversions, B.conversions, (v) => v.toLocaleString(), true],
    ['Conversion rate', A.conversionRate, B.conversionRate, pct, true],
    ['Completion rate', A.completionRate, B.completionRate, pct, true],
    ['Average donation', A.avgDonation, B.avgDonation, naira, true],
    ['Total raised', A.totalRaised, B.totalRaised, naira, true],
  ];
  const head = `<thead><tr><th>Metric</th>
      <th class="num"><span class="pill a">A · Control</span></th>
      <th class="num"><span class="pill b">B · Emotional</span></th></tr></thead>`;
  const body = rows.map(([label, a, b, fmt, compare]) => {
    const aWin = compare && a > b, bWin = compare && b > a;
    return `<tr>
      <td class="metric">${label}</td>
      <td class="num ${aWin ? 'win' : ''}">${fmt(a)}</td>
      <td class="num ${bWin ? 'win' : ''}">${fmt(b)}</td>
    </tr>`;
  }).join('');
  $('#compare-table').innerHTML = head + `<tbody>${body}</tbody>`;
}

function mkChart(id, config) {
  if (charts[id]) charts[id].destroy();
  charts[id] = new Chart($('#' + id), config);
}

function renderCharts(d) {
  const A = d.variants.A, B = d.variants.B;
  const baseOpts = { responsive: true, plugins: { legend: { display: false } }, scales: { y: { beginAtZero: true } } };

  // conversion rate
  mkChart('convChart', {
    type: 'bar',
    data: { labels: ['Control (A)', 'Emotional (B)'], datasets: [{ data: [A.conversionRate * 100, B.conversionRate * 100], backgroundColor: [COLORS.A, COLORS.B], borderRadius: 8, maxBarThickness: 90 }] },
    options: { ...baseOpts, plugins: { legend: { display: false }, tooltip: { callbacks: { label: (c) => c.parsed.y.toFixed(2) + '%' } } }, scales: { y: { beginAtZero: true, ticks: { callback: (v) => v + '%' } } } },
  });

  // funnel
  mkChart('funnelChart', {
    type: 'bar',
    data: {
      labels: ['Visitors', 'Engaged', 'Started', 'Donated'],
      datasets: [
        { label: 'Control (A)', data: [A.visitors, A.engaged, A.starts, A.conversions], backgroundColor: COLORS.A, borderRadius: 6 },
        { label: 'Emotional (B)', data: [B.visitors, B.engaged, B.starts, B.conversions], backgroundColor: COLORS.B, borderRadius: 6 },
      ],
    },
    options: { ...baseOpts, plugins: { legend: { display: true, position: 'bottom' } } },
  });

  // trend over time
  const days = [...new Set(d.trend.map((r) => r.day))].sort();
  const series = (v) => days.map((day) => { const m = d.trend.find((r) => r.day === day && r.variant === v); return m ? m.n : 0; });
  mkChart('trendChart', {
    type: 'line',
    data: {
      labels: days.map((x) => x.slice(5)),
      datasets: [
        { label: 'Control (A)', data: series('A'), borderColor: COLORS.A, backgroundColor: 'transparent', tension: .35, pointRadius: 2 },
        { label: 'Emotional (B)', data: series('B'), borderColor: COLORS.B, backgroundColor: 'transparent', tension: .35, pointRadius: 2 },
      ],
    },
    options: { ...baseOpts, plugins: { legend: { display: true, position: 'bottom' } } },
  });

  // money: avg donation (bars) + total raised (line on second axis)
  mkChart('moneyChart', {
    type: 'bar',
    data: {
      labels: ['Control (A)', 'Emotional (B)'],
      datasets: [
        { label: 'Avg donation', data: [A.avgDonation, B.avgDonation], backgroundColor: [COLORS.A, COLORS.B], borderRadius: 8, yAxisID: 'y', maxBarThickness: 70 },
        { label: 'Total raised', type: 'line', data: [A.totalRaised, B.totalRaised], borderColor: '#0f172a', backgroundColor: '#0f172a', yAxisID: 'y1', pointRadius: 4 },
      ],
    },
    options: {
      responsive: true,
      plugins: { legend: { display: true, position: 'bottom' }, tooltip: { callbacks: { label: (c) => c.dataset.label + ': ' + naira(c.parsed.y) } } },
      scales: {
        y: { beginAtZero: true, position: 'left', ticks: { callback: (v) => '₦' + (v / 1000) + 'k' } },
        y1: { beginAtZero: true, position: 'right', grid: { drawOnChartArea: false }, ticks: { callback: (v) => '₦' + (v / 1000) + 'k' } },
      },
    },
  });
}

function renderFeed(d) {
  $('#feed').innerHTML = d.recent.map((r) => {
    const name = r.donor_name || 'Anonymous';
    const initial = name.charAt(0).toUpperCase();
    return `<li>
      <span class="av" style="background:${COLORS[r.variant]}">${initial}</span>
      <div>
        <div class="who">${name} <span class="pill ${r.variant.toLowerCase()}">${r.variant}</span></div>
        <div class="msg">${r.message ? r.message : 'Donated to the fund'}</div>
      </div>
      <span class="amt">${naira(r.amount)}</span>
    </li>`;
  }).join('') || '<li class="msg">No donations yet.</li>';
}

$('#refresh-btn').addEventListener('click', load);
load();
setInterval(load, 10000);
