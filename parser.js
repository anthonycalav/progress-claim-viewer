// Reads the Progress Claim workbook (ExcelJS Workbook) into one plain object.
// Coloured cells in the spreadsheet are how levels are marked as claimed,
// so this reads cell fills as well as values.
function parseClaim(wb) {
  const sh = n => wb.getWorksheet(n);
  const num = x => (typeof x === 'number' && isFinite(x) ? x : 0);
  function v(ws, a) {
    if (!ws) return null;
    let x = ws.getCell(a).value;
    if (x && typeof x === 'object') {
      if (x instanceof Date) return x.toISOString().slice(0, 10);
      if ('result' in x) x = x.result;
      else if ('formula' in x || 'sharedFormula' in x) x = null;
      else if (x.richText) x = x.richText.map(r => r.text).join('');
      else if ('text' in x) x = x.text;
      if (x && typeof x === 'object' && x.error) x = null;
    }
    return x;
  }
  const n = (ws, a) => num(v(ws, a));
  const s = (ws, a) => { const x = v(ws, a); return x == null ? '' : String(x).trim(); };
  function fill(ws, a) {
    if (!ws) return null;
    const f = ws.getCell(a).fill;
    if (!f || f.type !== 'pattern' || !f.pattern || f.pattern === 'none') return null;
    const c = f.fgColor || {};
    return c.argb ? 'rgb:' + c.argb : c.theme != null ? 'theme:' + c.theme : 'filled';
  }
  const towers = [
    { id: 'A', levels: 23 }, { id: 'B', levels: 7 }, { id: 'C', levels: 22 }
  ];
  const baseLevels = ['UG', 'LG', 'B1', 'B2', 'B3'];
  const out = { sheets: wb.worksheets.map(w => w.name), towers, baseLevels };

  // Summary – unit progress per tower
  const S = sh('Summary');
  out.units = [];
  for (const [row, id] of [[22, 'A'], [12, 'B'], [2, 'C']]) {
    const head = s(S, 'A' + row);
    const m = head.match(/(\d+)\s*Units.*?(\d+)\s*Levels/i);
    const t = { id, heading: head, units: m ? +m[1] : 0, levels: m ? +m[2] : 0, rows: [] };
    for (let r = row + 1; r <= row + 8; r++) {
      const label = s(S, 'A' + r);
      if (label) t.rows.push({ label, count: n(S, 'B' + r), pct: n(S, 'C' + r) });
    }
    out.units.push(t);
  }

  // Design + Project management
  const D = sh('Design - PM');
  const dPct = n(D, 'B2');
  out.design = { pct: dPct, value: n(D, 'C2'), contract: dPct ? n(D, 'C2') / dPct : 250000, label: s(D, 'A2') };
  const pm = { total: n(D, 'B6'), approved: n(D, 'B8'), thisPct: n(S, 'F4'), thisValue: n(S, 'G4'), schedule: [] };
  for (let r = 11; r <= 40; r++) {
    const d = v(D, 'A' + r);
    if (!d) continue;
    pm.schedule.push({ month: String(d).slice(0, 7), inc: n(D, 'B' + r), cumPct: n(D, 'D' + r), cum: n(D, 'E' + r) });
  }
  out.pm = pm;

  // Site establishment
  const E = sh('Site Establishment');
  const site = { total: n(E, 'C2'), before: n(E, 'C3'), beforeNote: s(E, 'A3'), prevPct: n(E, 'B4'), prev: n(E, 'C4'),
    value: n(E, 'F15'), pct: n(E, 'F16'), items: [] };
  for (let r = 6; r <= 14; r++) {
    const name = s(E, 'A' + r);
    if (name) site.items.push({ name, value: n(E, 'B' + r), pct: n(E, 'C' + r), claim: n(E, 'D' + r), note: s(E, 'E' + r) });
  }
  out.site = site;

  // Temporary services
  const T = sh('Temps');
  const tb = { count: n(T, 'A14'), value: n(T, 'A15'), pct: n(T, 'A16'), cells: {} };
  tb.contract = tb.pct ? tb.value / tb.pct : 35000;
  baseLevels.forEach((lv, i) => {
    const r = 3 + i * 2;
    ['A', 'B', 'C'].forEach((z, j) => {
      const a = 'ABC'[j] + r, f = fill(T, a);
      tb.cells[lv + '-' + z] = { state: !f ? 0 : f === 'theme:4' ? 1 : 0.5, note: s(T, a).replace(/\s+/g, ' ') };
    });
  });
  const tt = {};
  [['A', 'F'], ['B', 'H'], ['C', 'J']].forEach(([id, col]) => {
    const levels = {};
    for (let r = 4; r <= 26; r++) {
      const lv = s(T, 'E' + r);
      if (lv && fill(T, col + r)) levels[lv] = 1;
    }
    const value = n(T, col + 34), pct = n(T, col + 31);
    tt[id] = { done: n(T, col + 29), of: n(T, col + 30), value, pct, contract: pct ? value / pct : 0, levels };
  });
  out.temps = { basement: tb, towers: tt };

  // Deckwork
  const K = sh('Deckwork');
  const db = { levels: {} };
  baseLevels.forEach((lv, i) => {
    const r = 4 + i * 2;
    db.levels[s(K, 'A' + r) || lv] = { pct: n(K, 'E' + r), value: n(K, 'F' + r), contract: 42000 };
  });
  const dt = {};
  [['A', 'I'], ['B', 'K'], ['C', 'M']].forEach(([id, col]) => {
    const levels = {};
    for (let r = 4; r <= 26; r++) {
      const lv = s(K, 'H' + r), val = n(K, col + r);
      if (lv && val) levels[lv] = { value: val, claimed: !!fill(K, col + r) };
    }
    dt[id] = { claimed: n(K, col + 29), total: n(K, col + 30), levels };
  });
  out.deck = { basement: db, towers: dt };

  // Lighting – lower floors
  const L = sh('Lighting - Lower Floors');
  const lmap = { 'Basement 3': 'B3', 'Basement 2': 'B2', 'Basement 1': 'B1', 'Lower Ground': 'LG', 'Upper Ground': 'UG' };
  out.lightLower = {};
  if (L) for (let r = 1; r <= L.rowCount; r++) {
    const name = s(L, 'A' + r);
    if (!lmap[name]) continue;
    const hdr = r + 1, cols = {};
    for (let c = 2; c <= 12; c++) {
      const h = s(L, String.fromCharCode(64 + c) + hdr);
      if (h && !cols[h]) cols[h] = String.fromCharCode(64 + c);
    }
    const tc = cols['Total'];
    const stages = [];
    let contract = 0, value = 0;
    for (let k = 3; k <= 5; k++) {
      const rr = r + k, b = n(L, 'B' + rr), cnt = n(L, tc + rr), of = n(L, tc + (r + 2));
      const pct = of ? cnt / of : 0, cl = pct * b;
      stages.push({ stage: s(L, 'A' + rr), contract: b, count: cnt, of, value: cl, pct });
      contract += b; value += cl;
    }
    const notes = [];
    for (let k = 1; k <= 5; k++) { const x = s(L, 'L' + (r + k)); if (x) notes.push(x); }
    out.lightLower[lmap[name]] = { stages, contract, value, pct: stages.reduce((a, b) => a + b.pct, 0) / 3, notes };
  }

  // Lighting – towers (units supplied per level)
  const LT = sh('Lighting - Towers');
  const lt = {};
  [['A', 'A', 'B', 'C', 'E'], ['B', 'G', 'H', 'I', 'K'], ['C', 'M', 'N', 'O', 'Q']].forEach(([id, lc, tcol, sc, cc]) => {
    const levels = {};
    for (let r = 5; r <= 28; r++) {
      const lv = s(LT, lc + r);
      if (lv) levels[lv] = { units: n(LT, tcol + r), supplied: n(LT, sc + r), value: n(LT, cc + r) };
    }
    lt[id] = { levels, value: n(LT, cc + 30) };
  });
  out.lightTowers = lt;

  // Submains
  const U = sh('Submains - Units');
  out.submains = {};
  [['A', 'C', 'J'], ['B', 'E', 'L'], ['C', 'G', 'N']].forEach(([id, uc, bc]) => {
    out.submains[id] = {
      units: n(U, uc + 5), unitsOf: n(U, uc + 6), unitsValue: n(U, uc + 10),
      bus: n(U, bc + 29), busOf: n(U, bc + 30), busValue: n(U, bc + 34)
    };
  });

  // Apartments checklist
  const AP = sh('Apartments');
  out.apartments = {};
  [['A', 1], ['B', 7], ['C', 13]].forEach(([id, c0]) => {
    const col = k => String.fromCharCode(64 + c0 + k);
    const t = { units: 0, submains: 0, nbn: 0, intercom: 0 };
    if (AP) for (let r = 2; r <= AP.rowCount; r++) {
      if (!s(AP, col(0) + r)) continue;
      t.units++;
      if (v(AP, col(1) + r) === true) t.submains++;
      if (v(AP, col(2) + r) === true) t.nbn++;
      if (v(AP, col(3) + r) === true) t.intercom++;
    }
    out.apartments[id] = t;
  });

  // Switchboards
  const SB = sh('Switchboards');
  const sb = [];
  const grab = (title, nc, dc, ic, r0, r1) => {
    const g = { title, total: 0, delivered: 0, installed: 0 };
    for (let r = r0; r <= r1; r++) {
      if (!s(SB, nc + r)) continue;
      g.total++;
      if (s(SB, dc + r)) g.delivered++;
      if (s(SB, ic + r)) g.installed++;
    }
    sb.push(g);
  };
  if (SB) {
    grab('Main switchboards', 'B', 'D', 'E', 3, 8);
    grab('House distribution boards', 'B', 'D', 'E', 11, 28);
    grab('Meter panels', 'H', 'J', 'K', 3, 28);
  }
  out.switchboards = sb;

  // Claim lines (cumulative, as the spreadsheet calculates them)
  const lines = [];
  const add = (group, item, value, contract, pct) => lines.push({ group, item, value, contract, pct: pct != null ? pct : contract ? value / contract : null });
  add('Preliminaries', 'Design', out.design.value, out.design.contract, out.design.pct);
  add('Preliminaries', 'Project management', pm.thisValue, pm.total, pm.thisPct);
  add('Preliminaries', 'Site establishment', site.value, site.total, site.pct);
  add('Temporary services', 'Basement', tb.value, tb.contract, tb.pct);
  for (const t of towers) add('Temporary services', 'Tower ' + t.id, tt[t.id].value, tt[t.id].contract, tt[t.id].pct);
  for (const lv of baseLevels) { const d = db.levels[lv]; if (d) add('Deckwork', 'Basement ' + lv, d.value, d.contract, d.pct); }
  for (const t of towers) add('Deckwork', 'Tower ' + t.id, dt[t.id].claimed, dt[t.id].total);
  for (const lv of baseLevels) { const l = out.lightLower[lv]; if (l) add('Lighting', 'Lower floors ' + lv, l.value, l.contract, l.pct); }
  for (const t of towers) add('Lighting', 'Tower ' + t.id + ' supply', lt[t.id].value, null, null);
  for (const t of towers) { const u = out.submains[t.id]; add('Submains', 'Tower ' + t.id + ' units', u.unitsValue, u.unitsOf * 1300, u.unitsOf ? u.units / u.unitsOf : 0); }
  for (const t of towers) { const u = out.submains[t.id]; add('Submains', 'Tower ' + t.id + ' busduct', u.busValue, u.busOf * 400, u.busOf ? u.bus / u.busOf : 0); }
  out.lines = lines;
  out.total = lines.reduce((a, b) => a + b.value, 0);
  return out;
}
if (typeof module !== 'undefined') module.exports = { parseClaim };
