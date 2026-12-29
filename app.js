(function () {
  const S = window.Sheet;
  const CFG = window.APP_CONFIG;
  const DEFS = window.FIELD_DEFS;
  const $ = (sel, el = document) => el.querySelector(sel);
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  const params = new URLSearchParams(location.search);
  const demo = !CFG.clientId || params.has('demo') || localStorage.getItem('pc.demo') === '1';

  const state = {
    backend: null,
    model: null,
    loadedAt: 0,
    view: 'entry',
    date: S.localTodayISO(),
    form: {},
    original: {},
    prefilledFrom: null,
    saving: false,
    error: null,
    account: null,
    filePath: localStorage.getItem('pc.filePath') || CFG.filePath,
    sheetName: localStorage.getItem('pc.sheetName') || CFG.sheetName,
  };

  // ---------- Outbox (saves made while offline) ----------
  const OUTBOX = 'pc.outbox';
  const outbox = {
    all() { try { return JSON.parse(localStorage.getItem(OUTBOX)) || []; } catch (_) { return []; } },
    put(iso, cells) {
      const list = this.all().filter((e) => e.iso !== iso);
      const prev = this.all().find((e) => e.iso === iso);
      const merged = Object.assign({}, prev ? Object.fromEntries(prev.cells.map((c) => [c.letter, c.value])) : {}, Object.fromEntries(cells.map((c) => [c.letter, c.value])));
      list.push({ iso, cells: Object.entries(merged).map(([letter, value]) => ({ letter, value })) });
      localStorage.setItem(OUTBOX, JSON.stringify(list));
    },
    remove(iso) { localStorage.setItem(OUTBOX, JSON.stringify(this.all().filter((e) => e.iso !== iso))); },
    get(iso) { return this.all().find((e) => e.iso === iso); },
  };

  // ---------- Helpers ----------
  const str = (v) => (v === null || v === undefined ? '' : String(v));
  function fmtDate(iso, opts) {
    return new Date(iso + 'T12:00:00').toLocaleDateString(undefined, opts || { weekday: 'short', month: 'short', day: 'numeric' });
  }
  function relDay(iso) {
    const d = S.diffDays(iso, S.localTodayISO());
    if (d === 0) return 'Today';
    if (d === -1) return 'Yesterday';
    if (d === 1) return 'Tomorrow';
    return d < 0 ? `${-d} days ago` : `In ${d} days`;
  }
  function toCellValue(raw, def) {
    const s = str(raw).trim();
    if (s === '') return '';
    if (def.type === 'number' && /^-?\d*\.?\d+$/.test(s)) return Number(s);
    return s;
  }
  function columnsByGroup() {
    const map = {};
    for (const c of state.model.columns) (map[c.def.group] = map[c.def.group] || []).push(c);
    return map;
  }
  function prevDayWithData(iso, letters) {
    const days = state.model.days;
    for (let i = days.length - 1; i >= 0; i--) {
      const d = days[i];
      if (d.iso >= iso) continue;
      if (letters.some((l) => str(d.values[l]) !== '')) return d;
    }
    return null;
  }
  function recentValues(letter, limit) {
    const seen = new Map();
    const days = state.model.days;
    for (let i = days.length - 1; i >= 0 && seen.size < (limit || 50); i--) {
      const v = str(days[i].values[letter]).trim();
      if (v && v !== '---' && !seen.has(v.toLowerCase())) seen.set(v.toLowerCase(), v);
    }
    return [...seen.values()];
  }
  function isDirty() {
    return Object.keys(state.form).some((k) => str(state.form[k]) !== str(state.original[k]));
  }
  function toast(msg, kind) {
    const t = $('#toast');
    t.textContent = msg;
    t.className = 'toast show ' + (kind || '');
    clearTimeout(toast._t);
    toast._t = setTimeout(() => (t.className = 'toast'), 2600);
  }

  // ---------- Loading ----------
  async function load(opts) {
    state.error = null;
    if (!opts || !opts.quiet) renderLoading('Loading your tracker…');
    try {
      const range = await state.backend.loadRange(state.filePath, state.sheetName);
      state.model = S.parseSheet(range, DEFS);
      state.loadedAt = Date.now();
      localStorage.setItem('pc.cache', JSON.stringify({ range, at: state.loadedAt }));
      await flushOutbox();
    } catch (e) {
      const cached = JSON.parse(localStorage.getItem('pc.cache') || 'null');
      if (cached && !state.model) {
        state.model = S.parseSheet(cached.range, DEFS);
        state.offline = true;
        toast('Offline: showing your last synced copy', 'warn');
      } else if (!state.model) {
        state.error = e.message || String(e);
        return renderError();
      } else {
        toast('Could not refresh: ' + (e.message || e), 'warn');
      }
    }
    openDate(state.date);
  }

  async function flushOutbox() {
    const items = outbox.all();
    if (!items.length) return;
    let sent = 0;
    for (const item of items) {
      try {
        await writeDay(item.iso, item.cells);
        outbox.remove(item.iso);
        sent++;
      } catch (e) {
        break;
      }
    }
    if (sent) {
      const range = await state.backend.loadRange(state.filePath, state.sheetName);
      state.model = S.parseSheet(range, DEFS);
      toast(`Synced ${sent} saved ${sent === 1 ? 'entry' : 'entries'} to Excel`, 'ok');
    }
  }

  // Make sure a row exists for iso (adds week blocks after the last day).
  async function ensureRow(iso) {
    let m = state.model;
    if (m.byDate[iso]) return m.byDate[iso].row;
    if (!m.lastDay || iso < m.lastDay.iso) throw new Error('That date is not in the tracker.');
    let guard = 0;
    while (!m.byDate[iso] && guard++ < 8) {
      const startISO = S.addDays(m.lastDay.iso, 1);
      state.backend.lastCol = m.lastCol;
      await state.backend.addWeek(m.lastDay.row + 1, startISO, S.weekLabel(startISO, m.event));
      const range = await state.backend.loadRange(state.filePath, state.sheetName);
      m = state.model = S.parseSheet(range, DEFS);
    }
    if (!m.byDate[iso]) throw new Error('Could not add rows for that date.');
    return m.byDate[iso].row;
  }

  async function writeDay(iso, cells) {
    const row = await ensureRow(iso);
    await state.backend.writeCells(row, cells);
  }

  // ---------- Entry ----------
  function openDate(iso) {
    state.date = iso;
    const m = state.model;
    const day = m.byDate[iso];
    state.form = {};
    state.original = {};
    for (const c of m.columns) {
      const v = day ? day.values[c.letter] : '';
      state.original[c.letter] = str(v);
      state.form[c.letter] = str(v);
    }
    // Unsynced edits for this date win over the sheet.
    const pending = outbox.get(iso);
    if (pending) for (const c of pending.cells) state.form[c.letter] = str(c.value);

    // Carry forward doses from the last day that had any.
    state.prefilledFrom = null;
    const groups = columnsByGroup();
    for (const g of DEFS.groups) {
      if (!g.carryForward || !groups[g.id]) continue;
      const letters = groups[g.id].map((c) => c.letter);
      if (letters.some((l) => state.form[l] !== '')) continue;
      if (iso > S.addDays(S.localTodayISO(), 1)) continue;
      const src = prevDayWithData(iso, letters);
      if (!src) continue;
      for (const l of letters) state.form[l] = str(src.values[l]);
      state.prefilledFrom = src.iso;
    }
    state.view = 'entry';
    render();
  }

  async function save() {
    if (state.saving) return;
    const cells = [];
    for (const c of state.model.columns) {
      if (str(state.form[c.letter]) !== str(state.original[c.letter])) {
        cells.push({ letter: c.letter, value: toCellValue(state.form[c.letter], c.def) });
      }
    }
    if (!cells.length) return toast('Nothing to save');
    state.saving = true;
    renderSaveBar();
    const iso = state.date;
    // Keep a copy first: if Microsoft wants a new sign-in, the page leaves
    // and this entry is sent when it comes back.
    const earlier = outbox.get(iso);
    outbox.put(iso, cells);
    try {
      await writeDay(iso, cells);
      outbox.remove(iso);
      const range = await state.backend.loadRange(state.filePath, state.sheetName);
      state.model = S.parseSheet(range, DEFS);
      state.saving = false;
      toast('Saved to Excel', 'ok');
      openDate(iso);
    } catch (e) {
      state.saving = false;
      const offline = !navigator.onLine || e instanceof TypeError;
      if (offline) {
        Object.assign(state.original, Object.fromEntries(cells.map((c) => [c.letter, str(c.value)])));
        toast('No connection. Saved on your phone and will sync later.', 'warn');
        render();
      } else {
        outbox.remove(iso);
        if (earlier) outbox.put(iso, earlier.cells);
        toast('Save failed: ' + (e.message || e), 'err');
        renderSaveBar();
      }
    }
  }

  // ---------- Rendering ----------
  function renderLoading(msg) {
    $('#main').innerHTML = `<div class="center"><div class="spinner"></div><p class="muted">${esc(msg)}</p></div>`;
    $('#tabs').hidden = true;
    $('#savebar').hidden = true;
  }
  function renderError() {
    $('#tabs').hidden = false;
    $('#savebar').hidden = true;
    $('#main').innerHTML = `
      <div class="card pad">
        <h2>Couldn't open the tracker</h2>
        <p class="muted">${esc(state.error)}</p>
        <p class="muted small">Looking for <b>${esc(state.filePath)}</b>, tab <b>${esc(state.sheetName)}</b>. You can change this in Settings.</p>
        <button class="btn primary" id="retry">Try again</button>
      </div>`;
    $('#retry').onclick = () => load();
  }
  function renderSignIn(known) {
    $('#tabs').hidden = true;
    $('#savebar').hidden = true;
    $('#main').innerHTML = `
      <div class="welcome">
        <div class="logo">✓</div>
        <h1>Daily Check-in</h1>
        <p class="muted">Log your check-ins straight into your Excel tracker in OneDrive.</p>
        <button class="btn primary big" id="signin">${known ? 'Continue as ' + esc(known) : 'Sign in with Microsoft'}</button>
        ${known ? '<button class="btn link" id="other">Use a different account</button>' : ''}
        <p class="muted small">The app only asks for access to your OneDrive files. Your sign-in stays on this phone.</p>
        <button class="btn link" id="trydemo">Try it with sample data</button>
      </div>`;
    $('#signin').onclick = () => (known ? state.backend.resume() : state.backend.signIn());
    if (known) $('#other').onclick = () => state.backend.signIn();
    $('#trydemo').onclick = () => { localStorage.setItem('pc.demo', '1'); location.reload(); };
  }

  function render() {
    $('#tabs').hidden = false;
    document.querySelectorAll('#tabs button').forEach((b) => b.classList.toggle('on', b.dataset.view === state.view));
    if (state.view === 'entry') renderEntry();
    else if (state.view === 'history') renderHistory();
    else renderSettings();
    window.scrollTo(0, 0);
  }

  function fieldHTML(c) {
    const d = c.def;
    const v = state.form[c.letter];
    const id = 'f_' + c.letter;
    if (d.type === 'bp') {
      const [sys, dia] = str(v).split('/');
      return `<div class="field bp" data-letter="${c.letter}">
        <label>${esc(d.label)}</label>
        <div class="bpin"><input inputmode="numeric" pattern="[0-9]*" placeholder="sys" data-bp="sys" value="${esc(sys || '')}" aria-label="${esc(d.label)} systolic">
        <span>/</span><input inputmode="numeric" pattern="[0-9]*" placeholder="dia" data-bp="dia" value="${esc(dia || '')}" aria-label="${esc(d.label)} diastolic"></div>
      </div>`;
    }
    if (d.type === 'number') {
      const hint = deltaHint(c);
      return `<div class="field num">
        <label for="${id}">${esc(d.label)}${hint}</label>
        <div class="numin"><input id="${id}" data-letter="${c.letter}" inputmode="decimal" value="${esc(v)}" placeholder="–">${d.unit ? `<span class="unit">${esc(d.unit)}</span>` : ''}</div>
      </div>`;
    }
    if (d.type === 'choice') {
      const opts = recentValues(c.letter, 6);
      return `<div class="field stack">
        <label for="${id}">${esc(d.label)}</label>
        <div class="chips">${opts.map((o) => `<button type="button" class="chip${o === str(v) ? ' on' : ''}" data-chip="${c.letter}" data-val="${esc(o)}">${esc(o)}</button>`).join('')}</div>
        <input id="${id}" data-letter="${c.letter}" value="${esc(v)}" placeholder="Type or pick one" autocomplete="off">
      </div>`;
    }
    if (d.type === 'textarea') {
      return `<div class="field stack"><label for="${id}">${esc(d.label)}</label>
        <textarea id="${id}" data-letter="${c.letter}" rows="3" placeholder="How did today go?">${esc(v)}</textarea></div>`;
    }
    const list = d.suggest ? `<datalist id="dl_${c.letter}">${recentValues(c.letter, 15).map((o) => `<option value="${esc(o)}">`).join('')}</datalist>` : '';
    return `<div class="field stack"><label for="${id}">${esc(d.label)}</label>
      <input id="${id}" data-letter="${c.letter}" value="${esc(v)}" ${d.suggest ? `list="dl_${c.letter}"` : ''} autocomplete="off">${list}</div>`;
  }

  function deltaHint(c) {
    if (!/^WT/.test(c.header)) return '';
    const cur = parseFloat(state.form[c.letter]);
    const prev = prevDayWithData(state.date, [c.letter]);
    if (isNaN(cur) || !prev) return '';
    const p = parseFloat(prev.values[c.letter]);
    if (isNaN(p)) return '';
    const d = Math.round((cur - p) * 10) / 10;
    const cls = d > 0 ? 'up' : d < 0 ? 'down' : '';
    return ` <span class="delta ${cls}">${d > 0 ? '+' : ''}${d} vs ${fmtDate(prev.iso, { month: 'short', day: 'numeric' })}</span>`;
  }

  function renderEntry() {
    const m = state.model;
    const iso = state.date;
    const day = m.byDate[iso];
    const groups = columnsByGroup();
    const today = S.localTodayISO();
    const first = m.days[0] && m.days[0].iso;
    let notice = '';
    if (!day && m.lastDay && iso > m.lastDay.iso) notice = `<div class="notice">This date isn't in the sheet yet. Saving will add a new week of rows.</div>`;
    if (!day && first && iso < first) notice = `<div class="notice warn">This date is before the tracker starts.</div>`;
    if (outbox.get(iso)) notice += `<div class="notice warn">Saved on this phone, waiting to sync to Excel.</div>`;
    let countdown = '';
    if (m.event) {
      const dd = S.diffDays(m.event.iso, iso);
      if (dd >= 0) countdown = `<div class="countdown">${esc(m.event.name)} · ${dd === 0 ? 'Show day!' : `${dd} days out (${(dd / 7).toFixed(1)} wks)`}</div>`;
    }

    const sections = DEFS.groups.filter((g) => groups[g.id]).map((g) => {
      let extra = '';
      if (g.carryForward) {
        extra = state.prefilledFrom
          ? `<div class="sub">Filled in from ${fmtDate(state.prefilledFrom)}. Change anything that's different.</div>`
          : `<button type="button" class="btn small ghost" id="copyprev">Copy from previous day</button>`;
      }
      const cls = g.id === 'day' ? '' : 'grid';
      let cols = groups[g.id];
      let more = '';
      if (g.carryForward && !state.showAllDoses) {
        // Hide doses not used in the last 3 weeks (still one tap away).
        const since = S.addDays(iso, -21);
        const recent = m.days.filter((d) => d.iso >= since && d.iso <= iso);
        const active = cols.filter((c) => str(state.form[c.letter]) !== '' || recent.some((d) => str(d.values[c.letter]) !== ''));
        if (active.length < cols.length) {
          more = `<button type="button" class="btn small ghost wide" id="showall">Show ${cols.length - active.length} more not used lately</button>`;
          cols = active;
        }
      }
      return `<section class="card"><header><h3>${esc(g.title)}</h3>${extra}</header>
        <div class="fields ${cls}">${cols.map(fieldHTML).join('')}</div>${more}</section>`;
    }).join('');

    $('#main').innerHTML = `
      <div class="datebar">
        <button class="iconbtn" id="prev" aria-label="Previous day">‹</button>
        <div class="datemid">
          <label class="datepick"><span class="big">${esc(fmtDate(iso))}</span>
            <input type="date" id="datein" value="${iso}" max="${S.addDays(today, 7)}"></label>
          <div class="muted small">${relDay(iso)}${iso !== today ? ` · <a href="#" id="gotoday">Go to today</a>` : ''}</div>
        </div>
        <button class="iconbtn" id="next" aria-label="Next day" ${iso >= S.addDays(today, 7) ? 'disabled' : ''}>›</button>
      </div>
      ${countdown}${notice}
      <form id="entry" autocomplete="off">${sections}</form>
      <div class="spacer"></div>`;

    $('#prev').onclick = () => guard(() => openDate(S.addDays(iso, -1)));
    $('#next').onclick = () => guard(() => openDate(S.addDays(iso, 1)));
    $('#datein').onchange = (e) => e.target.value && guard(() => openDate(e.target.value), () => (e.target.value = iso));
    const gt = $('#gotoday');
    if (gt) gt.onclick = (e) => { e.preventDefault(); guard(() => openDate(today)); };
    const sa = $('#showall');
    if (sa) sa.onclick = () => { state.showAllDoses = true; renderEntry(); };
    const cp = $('#copyprev');
    if (cp) cp.onclick = () => {
      const letters = groups.doses.map((c) => c.letter);
      const src = prevDayWithData(iso, letters);
      if (!src) return toast('No earlier day with doses');
      for (const l of letters) state.form[l] = str(src.values[l]);
      state.prefilledFrom = src.iso;
      renderEntry();
    };

    const form = $('#entry');
    form.addEventListener('submit', (e) => e.preventDefault());
    form.addEventListener('input', (e) => {
      const t = e.target;
      if (t.dataset.bp) {
        const wrap = t.closest('[data-letter]');
        const sys = $('[data-bp=sys]', wrap).value.trim();
        const dia = $('[data-bp=dia]', wrap).value.trim();
        state.form[wrap.dataset.letter] = sys || dia ? `${sys}/${dia}` : '';
        if (t.dataset.bp === 'sys' && sys.length >= 3) $('[data-bp=dia]', wrap).focus();
      } else if (t.dataset.letter) {
        state.form[t.dataset.letter] = t.value;
        if (t.closest('.chips') === null) {
          const chips = form.querySelectorAll(`[data-chip="${t.dataset.letter}"]`);
          chips.forEach((ch) => ch.classList.toggle('on', ch.dataset.val === t.value));
        }
      }
      renderSaveBar();
    });
    form.addEventListener('click', (e) => {
      const ch = e.target.closest('[data-chip]');
      if (!ch) return;
      const letter = ch.dataset.chip;
      const input = $('#f_' + letter);
      const on = !ch.classList.contains('on');
      input.value = on ? ch.dataset.val : '';
      input.dispatchEvent(new Event('input', { bubbles: true }));
    });
    renderSaveBar();
  }

  function renderSaveBar() {
    const bar = $('#savebar');
    if (state.view !== 'entry') { bar.hidden = true; return; }
    bar.hidden = false;
    const dirty = isDirty();
    const btn = $('#savebtn');
    btn.disabled = state.saving || !dirty;
    btn.textContent = state.saving ? 'Saving…' : dirty ? 'Save to Excel' : outbox.get(state.date) ? 'Waiting to sync' : 'All saved ✓';
    btn.classList.toggle('primary', dirty);
  }

  function guard(fn, onCancel) {
    if (state.view === 'entry' && isDirty() && !state.saving) {
      if (!confirm('You have unsaved changes for this day. Discard them?')) { if (onCancel) onCancel(); return; }
    }
    fn();
  }

  function sparkline(points) {
    if (points.length < 2) return '<p class="muted small">Not enough weigh-ins yet for a chart.</p>';
    const W = 340, H = 140, P = 22;
    const xs = points.map((p) => S.diffDays(p.iso, points[0].iso));
    const ys = points.map((p) => p.v);
    const minY = Math.min(...ys), maxY = Math.max(...ys);
    const spanY = maxY - minY || 1, spanX = xs[xs.length - 1] || 1;
    const X = (x) => P + (x / spanX) * (W - 2 * P);
    const Y = (y) => H - P - ((y - minY) / spanY) * (H - 2 * P);
    const avg = points.map((p, i) => {
      const win = points.filter((q) => S.diffDays(p.iso, q.iso) >= 0 && S.diffDays(p.iso, q.iso) < 7);
      return { x: xs[i], y: win.reduce((s, q) => s + q.v, 0) / win.length };
    });
    const line = (pts) => pts.map((p, i) => `${i ? 'L' : 'M'}${X(p.x).toFixed(1)},${Y(p.y).toFixed(1)}`).join('');
    const raw = points.map((p, i) => ({ x: xs[i], y: p.v }));
    return `<svg viewBox="0 0 ${W} ${H}" class="chart" role="img" aria-label="Morning weight trend">
      <text x="${P}" y="12" class="axis">${maxY.toFixed(1)}</text>
      <text x="${P}" y="${H - 4}" class="axis">${minY.toFixed(1)}</text>
      <path d="${line(raw)}" class="raw"/>
      ${raw.map((p) => `<circle cx="${X(p.x).toFixed(1)}" cy="${Y(p.y).toFixed(1)}" r="2.2" class="dot"/>`).join('')}
      <path d="${line(avg)}" class="avg"/>
    </svg>
    <div class="legend"><span class="k raw"></span>Weight AM <span class="k avg"></span>7-day average</div>`;
  }

  function renderHistory() {
    const m = state.model;
    const today = S.localTodayISO();
    const wt = m.columns.find((c) => c.header === 'WT AM');
    const bp = m.columns.find((c) => c.header === 'BP AM');
    const sl = m.columns.find((c) => c.header === 'Sleep');
    const tr = m.columns.find((c) => c.header === 'Training');
    const mn = m.columns.find((c) => c.header === 'Menu');
    const pts = wt ? m.days.filter((d) => typeof d.values[wt.letter] === 'number' && d.iso <= today).slice(-42).map((d) => ({ iso: d.iso, v: d.values[wt.letter] })) : [];
    const days = m.days.filter((d) => d.iso <= today).slice().reverse();
    const pending = new Set(outbox.all().map((e) => e.iso));
    const rows = days.map((d) => {
      const filled = m.columns.filter((c) => str(d.values[c.letter]) !== '').length;
      const bits = [
        wt && d.values[wt.letter] !== '' ? `<b>${esc(d.values[wt.letter])}</b> lb` : '',
        bp && d.values[bp.letter] ? `BP ${esc(d.values[bp.letter])}` : '',
        sl && d.values[sl.letter] !== '' ? `${esc(d.values[sl.letter])}h sleep` : '',
      ].filter(Boolean).join(' · ');
      const sub = [mn && d.values[mn.letter], tr && str(d.values[tr.letter]).trim() !== '---' && d.values[tr.letter]].filter(Boolean).map(esc).join(' · ');
      return `<button class="hrow" data-iso="${d.iso}">
        <div class="hdate"><span>${esc(fmtDate(d.iso, { weekday: 'short' }))}</span><b>${esc(fmtDate(d.iso, { month: 'short', day: 'numeric' }))}</b></div>
        <div class="hbody">${bits || `<span class="muted">${filled ? 'No weigh-in' : 'No entry yet'}</span>`}<div class="muted small">${sub}</div></div>
        <div class="hstat">${pending.has(d.iso) ? '<span class="pill warn">sync</span>' : filled ? '' : '<span class="pill">empty</span>'}›</div>
      </button>`;
    }).join('');
    $('#main').innerHTML = `
      <h2 class="title">History</h2>
      <section class="card pad">${sparkline(pts)}</section>
      <section class="card list">${rows || '<p class="pad muted">No days yet.</p>'}</section>
      <div class="spacer"></div>`;
    $('#main').querySelectorAll('.hrow').forEach((b) => (b.onclick = () => openDate(b.dataset.iso)));
  }

  function renderSettings() {
    const b = state.backend;
    const ago = state.loadedAt ? Math.round((Date.now() - state.loadedAt) / 60000) : null;
    $('#main').innerHTML = `
      <h2 class="title">Settings</h2>
      <section class="card pad">
        <h3>Account</h3>
        <p>${esc(state.account || '')}${b.mode === 'demo' ? ' <span class="pill warn">sample data</span>' : ''}</p>
        ${b.mode === 'demo'
          ? `<p class="muted small">Demo mode keeps sample data on this phone only.</p>
             ${CFG.clientId ? '<button class="btn" id="leavedemo">Use my real tracker</button>' : ''}
             <button class="btn ghost" id="resetdemo">Reset sample data</button>`
          : '<button class="btn" id="signout">Sign out</button>'}
      </section>
      <section class="card pad">
        <h3>Spreadsheet</h3>
        <label class="small muted" for="fpath">OneDrive path</label>
        <input id="fpath" value="${esc(state.filePath)}">
        <label class="small muted" for="sname">Tab name</label>
        <input id="sname" value="${esc(state.sheetName)}">
        <div class="row"><button class="btn" id="savepath">Save &amp; reload</button>
        ${b.file && b.file.webUrl ? `<a class="btn ghost" href="${esc(b.file.webUrl)}" target="_blank" rel="noopener">Open in Excel</a>` : ''}</div>
        <p class="muted small">${ago === null ? '' : `Last synced ${ago < 1 ? 'just now' : ago + ' min ago'}.`} ${outbox.all().length ? `${outbox.all().length} entries waiting to sync.` : ''}</p>
        <button class="btn ghost" id="reload">Reload from Excel</button>
      </section>
      <section class="card pad">
        <h3>About</h3>
        <p class="muted small">Daily Check-in v${esc(CFG.version)}. Columns come straight from the sheet's header row, so new columns you add in Excel show up here automatically.</p>
      </section>`;
    $('#savepath').onclick = () => {
      state.filePath = $('#fpath').value.trim().replace(/^\/+/, '');
      state.sheetName = $('#sname').value.trim();
      localStorage.setItem('pc.filePath', state.filePath);
      localStorage.setItem('pc.sheetName', state.sheetName);
      state.model = null;
      load();
    };
    $('#reload').onclick = () => load();
    const so = $('#signout'); if (so) so.onclick = () => confirm('Sign out of Microsoft on this phone?') && b.signOut();
    const rd = $('#resetdemo'); if (rd) rd.onclick = () => b.signOut();
    const ld = $('#leavedemo'); if (ld) ld.onclick = () => { localStorage.removeItem('pc.demo'); location.href = location.pathname; };
  }

  // ---------- Boot ----------
  async function boot() {
    document.querySelectorAll('#tabs button').forEach((btn) => {
      btn.onclick = () => guard(() => {
        if (!state.model) return;
        if (btn.dataset.view === 'entry') openDate(state.view === 'entry' ? S.localTodayISO() : state.date);
        else { state.view = btn.dataset.view; render(); renderSaveBar(); }
      });
    });
    $('#savebtn').onclick = save;
    window.addEventListener('online', () => state.model && !isDirty() && flushOutbox().then(() => state.view === 'entry' && !isDirty() && openDate(state.date)));
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible' && state.model && Date.now() - state.loadedAt > 5 * 60000 && !isDirty()) {
        load({ quiet: true });
      }
    });
    window.addEventListener('beforeunload', (e) => { if (isDirty() && !state.leaving) { e.preventDefault(); e.returnValue = ''; } });

    state.backend = demo ? new Data.DemoBackend() : new Data.GraphBackend(CFG);
    state.backend.onLeave = () => { state.leaving = true; };
    renderLoading('Starting…');
    try {
      const st = await state.backend.init();
      state.account = st.name;
      if (!st.signedIn) {
        if (!st.known) return renderSignIn();
        if (navigator.onLine) {
          if (!state.backend.canResume()) return renderSignIn(st.known);
          renderLoading('Signing you back in…');
          return await state.backend.resume();
        }
      }
      await load();
    } catch (e) {
      state.error = (e && (e.errorCode || e.message)) || String(e);
      renderError();
    }
  }

  if ('serviceWorker' in navigator && location.protocol === 'https:') {
    navigator.serviceWorker.register('sw.js').then((reg) => {
      reg.addEventListener('updatefound', () => {
        const nw = reg.installing;
        nw && nw.addEventListener('statechange', () => {
          if (nw.state === 'installed' && navigator.serviceWorker.controller) {
            const b = $('#updatebar');
            b.hidden = false;
            b.onclick = () => { if (!isDirty() || confirm('Discard unsaved changes and update?')) location.reload(); };
          }
        });
      });
    });
  }

  boot();
})();
