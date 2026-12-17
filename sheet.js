// Pure helpers for reading the tracker layout. No network or DOM here,
// so this file can be tested on its own.
(function (root) {
  const DAY_LETTERS = ['S', 'M', 'T', 'W', 'R', 'F', 'Sa'];

  function colToIndex(letters) {
    let n = 0;
    for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }
  function indexToCol(i) {
    let s = '';
    i += 1;
    while (i > 0) {
      const m = (i - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      i = Math.floor((i - 1) / 26);
    }
    return s;
  }
  function parseAddress(address) {
    // "'Daily Tracker'!A1:AN110" or "Sheet1!B2" -> { col, row }
    const ref = address.includes('!') ? address.split('!').pop() : address;
    const m = /^\$?([A-Z]+)\$?(\d+)/i.exec(ref);
    return { col: colToIndex(m[1]), row: parseInt(m[2], 10) };
  }

  // Excel serial date <-> ISO yyyy-mm-dd (dates treated as UTC days).
  function serialToISO(serial) {
    const ms = Math.round((serial - 25569) * 86400000);
    return new Date(ms).toISOString().slice(0, 10);
  }
  function isoToSerial(iso) {
    return Date.parse(iso + 'T00:00:00Z') / 86400000 + 25569;
  }
  function addDays(iso, n) {
    const d = new Date(iso + 'T00:00:00Z');
    d.setUTCDate(d.getUTCDate() + n);
    return d.toISOString().slice(0, 10);
  }
  function diffDays(a, b) {
    return Math.round((Date.parse(a + 'T00:00:00Z') - Date.parse(b + 'T00:00:00Z')) / 86400000);
  }
  function dayLetter(iso) {
    return DAY_LETTERS[new Date(iso + 'T00:00:00Z').getUTCDay()];
  }
  function localTodayISO() {
    const d = new Date();
    return new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
  }

  function fieldDefFor(header, afterComments, defs) {
    const known = defs.fields[header];
    if (known) return Object.assign({ label: header }, known);
    const base = afterComments ? defs.afterCommentsDefault : defs.otherDefault;
    return Object.assign({ label: header }, base);
  }

  // Turn a Graph "usedRange" response (address, values, text, formulas)
  // into a model of days and columns.
  function parseSheet(range, defs) {
    const start = parseAddress(range.address);
    const values = range.values || [];
    const texts = range.text || values;
    const formulas = range.formulas || values;
    const cell = (grid, r, c) => {
      const row = grid[r - start.row];
      if (!row) return '';
      const v = row[c - start.col];
      return v === undefined || v === null ? '' : v;
    };
    const lastRow = start.row + values.length - 1;
    const dCol = colToIndex('D');
    const cCol = colToIndex('C');

    // Header row: the first row with "Comments" or "WT AM" in it.
    let headerRow = null;
    for (let r = start.row; r <= lastRow && !headerRow; r++) {
      const row = values[r - start.row] || [];
      if (row.some((v) => v === 'WT AM' || v === 'Comments')) headerRow = r;
    }
    if (!headerRow) throw new Error('Could not find the header row (looked for "WT AM" or "Comments").');

    const headerCells = values[headerRow - start.row];
    const columns = [];
    let afterComments = false;
    for (let i = 0; i < headerCells.length; i++) {
      const c = start.col + i;
      if (c <= dCol) continue;
      const h = String(headerCells[i] || '').trim();
      if (!h) continue;
      const def = fieldDefFor(h, afterComments, defs);
      columns.push({ letter: indexToCol(c), index: c, header: h, def });
      if (h === 'Comments') afterComments = true;
    }

    const days = [];
    for (let r = headerRow + 1; r <= lastRow; r++) {
      const d = cell(values, r, dCol);
      const letter = String(cell(values, r, cCol)).trim();
      if (typeof d !== 'number' || d < 30000 || !DAY_LETTERS.includes(letter)) continue;
      const iso = serialToISO(d);
      const vals = {};
      for (const col of columns) {
        let v = col.def.type === 'bp' ? cell(texts, r, col.index) : cell(values, r, col.index);
        if (typeof v === 'string') v = v.trim();
        const f = cell(formulas, r, col.index);
        vals[col.letter] = v;
        if (typeof f === 'string' && f.startsWith('=')) vals['_f_' + col.letter] = f;
      }
      days.push({ row: r, iso, values: vals });
    }
    days.sort((a, b) => (a.iso < b.iso ? -1 : 1));

    // Event name and date (row 2: name in E, date in G), if present.
    let event = null;
    const evDate = cell(values, 2, colToIndex('G'));
    if (typeof evDate === 'number' && evDate > 30000) {
      event = { name: String(cell(values, 2, colToIndex('E')) || 'Show'), iso: serialToISO(evDate) };
    }

    const firstCol = columns.length ? columns[0].letter : 'E';
    const lastCol = columns.length ? columns[columns.length - 1].letter : 'E';
    return {
      headerRow,
      columns,
      days,
      byDate: Object.fromEntries(days.map((d) => [d.iso, d])),
      lastDay: days[days.length - 1] || null,
      event,
      firstCol,
      lastCol,
    };
  }

  // Column A label for a new week block.
  function weekLabel(startISO, event) {
    if (event && event.iso >= startISO) {
      const weeks = Math.ceil(diffDays(event.iso, startISO) / 7) || 1;
      return weeks + ' Wks out';
    }
    const [, m, d] = startISO.split('-');
    return 'Wk of ' + parseInt(m, 10) + '/' + parseInt(d, 10);
  }

  // Excel reads text beginning with = + - @ as a formula; mark it as text.
  function safeCellValue(v) {
    if (typeof v === 'string' && /^[=+\-@]/.test(v)) return "'" + v;
    return v;
  }

  const api = {
    DAY_LETTERS, colToIndex, indexToCol, parseAddress, serialToISO, isoToSerial,
    addDays, diffDays, dayLetter, localTodayISO, parseSheet, weekLabel, safeCellValue,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.Sheet = api;
})(typeof window !== 'undefined' ? window : globalThis);
