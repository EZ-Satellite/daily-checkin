// Data backends. GraphBackend talks to the Excel file in OneDrive through
// Microsoft Graph. DemoBackend keeps a sample sheet in this browser so the
// app can be tried without signing in.
(function () {
  const S = window.Sheet;
  const GRAPH = 'https://graph.microsoft.com/v1.0';

  function runsOf(cells) {
    // Group [{letter, value}] into runs of adjacent columns.
    const sorted = cells
      .map((c) => ({ ...c, i: S.colToIndex(c.letter) }))
      .sort((a, b) => a.i - b.i);
    const runs = [];
    for (const c of sorted) {
      const last = runs[runs.length - 1];
      if (last && last.end === c.i - 1) {
        last.values.push(c.value);
        last.end = c.i;
      } else runs.push({ start: c.i, end: c.i, values: [c.value] });
    }
    return runs;
  }

  class GraphBackend {
    constructor(cfg) {
      this.cfg = cfg;
      this.mode = 'graph';
      this.account = null;
      this.itemId = localStorage.getItem('pc.itemId') || null;
      this.itemPath = localStorage.getItem('pc.itemPath') || null;
      this.file = null;
    }

    get redirectUri() {
      return location.origin + location.pathname.replace(/index\.html$/, '');
    }

    async init() {
      this.pca = new msal.PublicClientApplication({
        auth: { clientId: this.cfg.clientId, authority: this.cfg.authority, redirectUri: this.redirectUri },
        cache: { cacheLocation: 'localStorage' },
      });
      await this.pca.initialize();
      const res = await this.pca.handleRedirectPromise({ navigateToLoginRequestUrl: false });
      if (res && res.account) {
        localStorage.setItem('pc.account', res.account.homeAccountId);
        sessionStorage.removeItem('pc.resuming');
      }
      const mine = localStorage.getItem('pc.account');
      this.account = mine
        ? this.pca.getAllAccounts().find((a) => a.homeAccountId === mine) || null
        : this.pca.getActiveAccount() || this.pca.getAllAccounts()[0] || null; // signed in before v1.1.0
      if (this.account) localStorage.setItem('pc.account', this.account.homeAccountId);
      if (this.account) {
        this.pca.setActiveAccount(this.account);
        localStorage.setItem('pc.hint', JSON.stringify({ user: this.account.username, tenant: this.account.tenantId }));
      }
      const hint = this.hint();
      return {
        signedIn: !!this.account,
        known: hint && hint.user,
        name: this.account ? this.account.name || this.account.username : hint && hint.user,
      };
    }

    // Who signed in here last. MSAL forgets the account when the app is fully
    // closed (unless Microsoft reports "Keep me signed in"), and Microsoft
    // ends a web app's sign-in after 24 hours. Knowing the name lets us go
    // back through Microsoft without the account picker; if the person chose
    // to stay signed in there, it usually returns with nothing to type.
    hint() {
      try { return JSON.parse(localStorage.getItem('pc.hint')); } catch (_) { return null; }
    }

    // Tried once per opening, so a problem at Microsoft cannot cause a loop.
    canResume() { return !!this.hint() && !sessionStorage.getItem('pc.resuming'); }

    async resume() {
      const hint = this.hint();
      sessionStorage.setItem('pc.resuming', '1');
      if (this.onLeave) this.onLeave();
      const req = { scopes: this.cfg.scopes, loginHint: hint.user };
      if (hint.tenant === '9188040d-6c67-4c5b-b112-36a304b66dad') req.domainHint = 'consumers';
      await this.pca.loginRedirect(req);
      return new Promise(() => {}); // page is leaving
    }

    signIn() {
      return this.pca.loginRedirect({ scopes: this.cfg.scopes, prompt: 'select_account' });
    }

    async signOut() {
      localStorage.removeItem('pc.itemId');
      localStorage.removeItem('pc.itemPath');
      localStorage.removeItem('pc.account');
      localStorage.removeItem('pc.hint');
      await this.pca.logoutRedirect({ account: this.account, postLogoutRedirectUri: this.redirectUri });
    }

    async token(force) {
      if (!navigator.onLine) throw new TypeError('No connection');
      if (!this.account) return this.resume();
      try {
        const r = await this.pca.acquireTokenSilent({ scopes: this.cfg.scopes, account: this.account, forceRefresh: !!force });
        return r.accessToken;
      } catch (e) {
        if (e instanceof msal.InteractionRequiredAuthError || /interaction_required|login_required|consent_required/.test(e.errorCode || '')) {
          return this.resume();
        }
        throw e;
      }
    }

    async api(method, path, body, retried) {
      const tok = await this.token(retried);
      const res = await fetch(GRAPH + path, {
        method,
        headers: Object.assign({ Authorization: 'Bearer ' + tok }, body ? { 'Content-Type': 'application/json' } : {}),
        body: body ? JSON.stringify(body) : undefined,
      });
      if (res.status === 401 && !retried) return this.api(method, path, body, true);
      if ((res.status === 429 || res.status === 503 || res.status === 504) && !retried) {
        await new Promise((r) => setTimeout(r, 1500));
        return this.api(method, path, body, true);
      }
      if (!res.ok) {
        let msg = res.status + ' ' + res.statusText;
        try { const j = await res.json(); if (j.error) msg = j.error.message || j.error.code || msg; } catch (_) {}
        const err = new Error(msg);
        err.status = res.status;
        throw err;
      }
      if (res.status === 204) return null;
      return res.json();
    }

    async resolveFile(path) {
      if (this.itemId && this.itemPath === path) return this.itemId;
      const enc = path.split('/').map(encodeURIComponent).join('/');
      const item = await this.api('GET', `/me/drive/root:/${enc}?$select=id,name,webUrl`);
      this.itemId = item.id;
      this.itemPath = path;
      this.file = { name: item.name, webUrl: item.webUrl };
      localStorage.setItem('pc.itemId', item.id);
      localStorage.setItem('pc.itemPath', path);
      return item.id;
    }

    ws() {
      return `/me/drive/items/${this.itemId}/workbook/worksheets('${encodeURIComponent(this.sheetName)}')`;
    }

    async usedRange() {
      try {
        return await this.api('GET', this.ws() + '/usedRange(valuesOnly=false)?$select=address,values,text,formulas');
      } catch (e) {
        if (e.status === 400) return this.api('GET', this.ws() + '/usedRange(valuesOnly=false)');
        throw e;
      }
    }

    async loadRange(path, sheetName) {
      this.sheetName = sheetName;
      try {
        await this.resolveFile(path);
        return await this.usedRange();
      } catch (e) {
        if (e.status === 404 && this.itemId) {
          // File was moved or replaced: look it up again by path.
          this.itemId = null;
          localStorage.removeItem('pc.itemId');
          await this.resolveFile(path);
          return await this.usedRange();
        }
        throw e;
      }
    }

    async writeCells(row, cells) {
      for (const run of runsOf(cells)) {
        const addr = S.indexToCol(run.start) + row + ':' + S.indexToCol(run.end) + row;
        await this.api('PATCH', this.ws() + `/range(address='${addr}')`, { values: [run.values.map(S.safeCellValue)] });
      }
    }

    async addWeek(insertRow, startISO, label) {
      const end = insertRow + 6;
      await this.api('POST', this.ws() + `/range(address='${insertRow}:${end}')/insert`, { shift: 'Down' });
      const rows = [];
      for (let i = 0; i < 7; i++) {
        rows.push([S.dayLetter(S.addDays(startISO, i)), `=D${insertRow + i - 1}+1`]);
      }
      await this.api('PATCH', this.ws() + `/range(address='C${insertRow}:D${end}')`, { formulas: rows });
      await this.api('PATCH', this.ws() + `/range(address='A${insertRow}')`, { values: [[label]] });
      try {
        await this.api('POST', this.ws() + `/range(address='A${insertRow}:A${end}')/merge`, { across: false });
      } catch (_) { /* label still written; merge is cosmetic */ }
      await this.formatWeek(insertRow, end);
    }

    // New rows copy the style of the row above (the old Saturday), so
    // restore the week-block look: thin lines between days, a medium line
    // above Sunday and below Saturday, no leftover highlight, rows sized
    // to fit. Formatting problems never block saving.
    async formatWeek(start, end) {
      const lastCol = this.lastCol || 'AF';
      const block = `B${start}:${lastCol}${end}`;
      const fmt = (path, method, body) =>
        this.api(method, this.ws() + `/range(address='${block}')/format${path}`, body).catch(() => null);
      await fmt('/fill/clear', 'POST', {});
      await fmt('/font', 'PATCH', { color: '#000000', bold: false });
      await fmt('/borders/InsideHorizontal', 'PATCH', { style: 'Continuous', weight: 'Thin', color: '#000000' });
      await fmt('/borders/EdgeTop', 'PATCH', { style: 'Continuous', weight: 'Medium', color: '#000000' });
      await fmt('/borders/EdgeBottom', 'PATCH', { style: 'Continuous', weight: 'Medium', color: '#000000' });
      const col = `A${start}:A${end}`;
      await this.api('PATCH', this.ws() + `/range(address='${col}')/format/borders/EdgeTop`, { style: 'Continuous', weight: 'Medium', color: '#000000' }).catch(() => null);
      await this.api('PATCH', this.ws() + `/range(address='${col}')/format/borders/EdgeBottom`, { style: 'Continuous', weight: 'Medium', color: '#000000' }).catch(() => null);
      await this.api('POST', this.ws() + `/range(address='${start}:${end}')/format/autofitRows`, {}).catch(() => null);
    }
  }

  // ---------- Demo ----------
  const DEMO_KEY = 'pc.demoSheet';
  const DEMO_HEADERS = ['WT AM', 'WT PM', 'BP AM', 'BP PM', 'BG AM', 'BG PM', 'HR', 'Sleep', 'Menu', 'Training',
    'Cardio', 'Posing', 'Comments', 'Dose 1', 'Dose 2', 'Dose 3', 'Dose 4'];

  function buildDemo() {
    const today = S.localTodayISO();
    const dow = new Date(today + 'T00:00:00Z').getUTCDay();
    const start = S.addDays(today, -dow - 21); // Sunday, 3 weeks back
    const width = 4 + DEMO_HEADERS.length; // A..D + fields
    const blank = () => new Array(width).fill('');
    const values = [blank(), blank(), blank()];
    values[1][4] = 'Demo Classic';
    values[1][6] = S.isoToSerial(S.addDays(today, 30));
    DEMO_HEADERS.forEach((h, i) => (values[2][4 + i] = h));
    const formulas = values.map((r) => r.slice());
    const splits = ['Push', 'Pull', 'Legs', 'Arms', 'Chest', 'Back', ' ---'];
    let wt = 214.6;
    for (let i = 0; i < 28; i++) {
      const iso = S.addDays(start, i);
      const r = blank();
      const f = blank();
      const row = 4 + i;
      if (i % 7 === 0) r[0] = f[0] = S.weekLabel(iso, { iso: S.addDays(today, 30) });
      r[2] = f[2] = S.dayLetter(iso);
      r[3] = S.isoToSerial(iso);
      f[3] = i === 0 ? r[3] : `=D${row - 1}+1`;
      if (iso < today) {
        wt -= 0.25 + Math.sin(i) * 0.4;
        const vals = [Math.round(wt * 10) / 10, Math.round((wt + 4.2) * 10) / 10, `${108 + (i % 9)}/${62 + (i % 7)}`, '',
          76 + (i % 8), '', 58 + (i % 6), 6 + (i % 5) * 0.5, i % 7 === 6 ? 'NonTraining' : 'Training', splits[i % 7],
          '30 Fasted Tread', i % 3 === 0 ? 'Posing 20m' : '', i % 5 === 0 ? 'Felt good, strong session' : '', 40, 50, 25, 1];
        vals.forEach((v, k) => (r[4 + k] = f[4 + k] = v));
      }
      values.push(r);
      formulas.push(f);
    }
    return { address: `Sheet!A1:${S.indexToCol(width - 1)}${values.length}`, values, formulas };
  }

  class DemoBackend {
    constructor() { this.mode = 'demo'; this.file = { name: 'Demo tracker (sample data)', webUrl: null }; }
    async init() { return { signedIn: true, name: 'Demo mode' }; }
    signIn() {}
    async signOut() { localStorage.removeItem(DEMO_KEY); location.reload(); }
    grid() {
      let g = null;
      try { g = JSON.parse(localStorage.getItem(DEMO_KEY)); } catch (_) {}
      if (!g) { g = buildDemo(); this.save(g); }
      return g;
    }
    save(g) { localStorage.setItem(DEMO_KEY, JSON.stringify(g)); }
    async loadRange() {
      await new Promise((r) => setTimeout(r, 250));
      const g = this.grid();
      return { address: g.address, values: g.values, text: g.values.map((r) => r.map((v) => (v === '' ? '' : String(v)))), formulas: g.formulas };
    }
    async writeCells(row, cells) {
      await new Promise((r) => setTimeout(r, 300));
      const g = this.grid();
      for (const c of cells) {
        const i = S.colToIndex(c.letter);
        g.values[row - 1][i] = c.value;
        g.formulas[row - 1][i] = c.value;
      }
      this.save(g);
    }
    async addWeek(insertRow, startISO, label) {
      const g = this.grid();
      const width = g.values[0].length;
      for (let i = 0; i < 7; i++) {
        const iso = S.addDays(startISO, i);
        const r = new Array(width).fill('');
        const f = new Array(width).fill('');
        if (i === 0) r[0] = f[0] = label;
        r[2] = f[2] = S.dayLetter(iso);
        r[3] = S.isoToSerial(iso);
        f[3] = `=D${insertRow + i - 1}+1`;
        g.values.splice(insertRow - 1 + i, 0, r);
        g.formulas.splice(insertRow - 1 + i, 0, f);
      }
      g.address = `Sheet!A1:${S.indexToCol(width - 1)}${g.values.length}`;
      this.save(g);
    }
  }

  window.Data = { GraphBackend, DemoBackend, runsOf };
})();
