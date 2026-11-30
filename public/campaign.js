// Donor-facing campaign page. Fetches the randomly-assigned variant and renders it.
const $ = (s, r = document) => r.querySelector(s);
const naira = (n) => '₦' + Math.round(n).toLocaleString('en-NG');

let state = { variant: null, design: null, campaign: null, totals: null, selectedAmount: null };

async function track(type) {
  try { await fetch('/api/track', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ type }) }); }
  catch { /* non-blocking */ }
}

async function init() {
  const [assignRes, resultsRes] = await Promise.all([
    fetch('/api/assign').then((r) => r.json()),
    fetch('/api/results').then((r) => r.json()),
  ]);
  state.variant = assignRes.variant;
  state.design = assignRes.design;
  state.campaign = assignRes.campaign;
  state.totals = resultsRes.totals;

  document.documentElement.style.setProperty('--accent', state.design.accent);
  $('#exp-variant').textContent = `Variant ${state.variant} — ${state.design.shortLabel}`;
  $('#exp-badge').hidden = false;

  state.variant === 'B' ? renderEmotional() : renderControl();
  wireModal();
}

function progressPanel() {
  const { raised, goal, donations } = state.totals;
  const pct = Math.min(100, (raised / goal) * 100);
  const d = state.design;
  const daysLeft = state.campaign.deadlineDays;

  if (!d.showProgress) {
    // Control: minimal, factual donate box
    return `
      <div class="panel">
        <div class="raised-row"><span class="raised-num">${naira(raised)}</span></div>
        <div class="raised-of">raised toward a ${naira(goal)} goal</div>
        <p class="body-copy" style="margin:16px 0 18px">Contributions are tax-deductible and processed by the university advancement office.</p>
        <button class="btn-primary btn-block" id="open-donate">${d.cta}</button>
      </div>`;
  }

  // Emotional: rich progress + urgency + impact framing
  const impact = d.suggestedAmounts.map((a) =>
    `<li><span class="tick">✓</span><span><span class="amt">${naira(a.value)}</span> — ${a.impact}</span></li>`).join('');
  return `
    <div class="panel">
      <div class="raised-row">
        <span class="raised-num">${naira(raised)}</span>
        <span class="raised-of">of ${naira(goal)}</span>
      </div>
      <div class="progress"><span style="width:${pct}%"></span></div>
      <div class="panel-meta">
        <span><b>${donations}</b> donors</span>
        <span><b>${Math.round(pct)}%</b> funded</span>
      </div>
      <div class="urgency">⏳ Only ${daysLeft} days left to reach the goal</div>
      <ul class="impact-list">${impact}</ul>
      <button class="btn-primary btn-block" id="open-donate">${d.cta}</button>
      <div class="donor-count">💛 Join ${donations} people who already gave</div>
    </div>`;
}

function renderControl() {
  const d = state.design;
  $('#campaign-root').innerHTML = `
    <div class="layout">
      <section>
        <span class="eyebrow">University Advancement Office</span>
        <h1 class="headline" style="font-family:Inter,sans-serif;font-weight:700">${d.headline}</h1>
        <p class="subhead">${d.subhead}</p>
        <div class="hero-band">Fund: ${state.campaign.title} · Beneficiary: ${state.campaign.beneficiary}</div>
        <p class="body-copy">${d.body}</p>
      </section>
      <aside>${progressPanel()}</aside>
    </div>`;
}

function renderEmotional() {
  const d = state.design;
  $('#campaign-root').innerHTML = `
    <div class="layout">
      <section>
        <span class="eyebrow"><span class="exp-dot"></span> ${state.campaign.title}</span>
        <div class="hero-image" style="margin-top:18px">
          <img src="student.svg" alt="A hopeful student" />
          <span class="img-tag">Amara, Faculty of Computing</span>
        </div>
        <h1 class="headline">${d.headline}</h1>
        <p class="subhead">${d.subhead}</p>
        <p class="body-copy">${d.body}</p>
        <blockquote class="story">
          <q>${d.story.quote.replace(/[“”"]/g, '')}</q>
          <span class="who">— ${d.story.author}</span>
        </blockquote>
      </section>
      <aside>${progressPanel()}</aside>
    </div>`;
}

function buildAmountGrid() {
  const d = state.design;
  const amounts = d.suggestedAmounts.map((a) => (typeof a === 'object' ? a : { value: a, impact: null }));
  $('#amount-grid').innerHTML = amounts.map((a) => `
    <button class="amount-btn" data-amount="${a.value}">
      <span class="v">${naira(a.value)}</span>
      ${a.impact ? `<span class="i">${a.impact}</span>` : ''}
    </button>`).join('');

  $('#amount-grid').querySelectorAll('.amount-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      $('#amount-grid').querySelectorAll('.amount-btn').forEach((b) => b.classList.remove('selected'));
      btn.classList.add('selected');
      $('#custom-amount').value = '';
      setAmount(Number(btn.dataset.amount));
    });
  });
}

function setAmount(v) {
  state.selectedAmount = v;
  $('#submit-amount').textContent = v ? naira(v) : '';
}

function wireModal() {
  $('#campaign-root').addEventListener('click', (e) => {
    if (e.target.id === 'open-donate') openDonate();
  });
  $('#modal-close').addEventListener('click', () => ($('#donate-modal').hidden = true));
  $('#success-close').addEventListener('click', () => ($('#success-modal').hidden = true));

  $('#custom-amount').addEventListener('input', (e) => {
    $('#amount-grid').querySelectorAll('.amount-btn').forEach((b) => b.classList.remove('selected'));
    setAmount(Number(e.target.value));
  });

  $('#submit-donation').addEventListener('click', submitDonation);

  // Switch / re-roll variant for the live demo
  $('#switch-variant').addEventListener('click', () => {
    document.cookie = 'sid=; Max-Age=0; path=/';
    document.cookie = 'variant=; Max-Age=0; path=/';
    location.reload();
  });
}

function openDonate() {
  track('cta_click');
  track('donation_start');
  $('#modal-title').textContent = state.variant === 'B' ? 'Stand with Amara' : 'Make a donation';
  $('#modal-sub').textContent = state.variant === 'B'
    ? 'Every naira goes directly to a student’s fees.'
    : 'Choose an amount to contribute to the fund.';
  buildAmountGrid();
  setAmount(null);
  $('#custom-amount').value = '';
  $('#donor-name').value = '';
  $('#donor-message').value = '';
  $('#donate-modal').hidden = false;
}

async function submitDonation() {
  const amount = state.selectedAmount;
  if (!amount || amount <= 0) { alert('Please choose or enter an amount.'); return; }
  const body = {
    amount,
    name: $('#donor-name').value.trim(),
    message: $('#donor-message').value.trim(),
  };
  const btn = $('#submit-donation');
  btn.disabled = true; btn.textContent = 'Processing…';
  try {
    const res = await fetch('/api/donate', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) }).then((r) => r.json());
    if (!res.ok) throw new Error(res.error || 'failed');
    $('#donate-modal').hidden = true;
    $('#success-text').textContent = `Your gift of ${naira(amount)} to ${state.campaign.title} has been recorded. Thank you for making a difference!`;
    $('#success-modal').hidden = false;
    // refresh totals so the progress bar moves
    state.totals = (await fetch('/api/results').then((r) => r.json())).totals;
    if ($('#open-donate')) (state.variant === 'B' ? renderEmotional() : renderControl());
  } catch (e) {
    alert('Something went wrong. Please try again.');
  } finally {
    btn.disabled = false; btn.innerHTML = 'Donate <span id="submit-amount"></span>';
  }
}

init();
