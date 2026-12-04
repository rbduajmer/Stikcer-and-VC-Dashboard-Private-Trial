// ===== SETTINGS: apni 4 sheets ki ID aur tab ka naam yahan daalo =====
// Sheet ID = link me /d/ aur /edit ke beech ka lamba text
const SOURCES = {
  dd: { id: '1zuZvJcyFuvti5zZaf1q6rejkbVlB7leWJOoUOxieHD0',  tab: 'Form Responses 1', mode: 'dbu',
        div: 'division', unit: 'dbu name', sup: 'stickers supplie' },
  ds: { id: '1EvsTIzGykZUVgftyc_xxruFtEwjhn6liBb7Jc4QRu9M',        tab: 'Form Responses 1', mode: 'dbusticker',
        div: 'name of division', unit: 'name of dbu', sup: 'stickers supplie' },
  sv: { id: '1v4wDEAH1Nh7QYpawSWTdrN2MF6NelpbKi5AebRcO1gQ', tab: 'Form Responses 1', mode: 'sub',
        div: 'मंडल', unit: 'उपमंडल', sup: 'visiting card supplied' },
  ss: { id: '1QtiINFoD2ntihzP9v0sar-ZdhCItJTMKp3cud0Tyj9A',       tab: 'Form Responses 1', mode: 'sub',
        div: 'name of division', unit: 'name of sub division', sup: 'stcikers supplied' }
};
// DBU ke alag-alag spelling ko ek naam me milane ke liye
const DBU_KEYS = [['madanganj','Madanganj HO'],['nasirabad','Nasirabad HO'],['beawar','Beawar HO'],
  ['ajmer','Ajmer HO'],['bhilwara','Bhilwara HO'],['chittorgarh','Chittorgarh HO'],['banswara','Banswara HO'],
  ['basnwara','Banswara HO'],['dungarpur','Dungarpur HO'],['jhalawar','Jhalawar HO'],['kota','Kota HO'],
  ['ngm','NGM HO'],['bundi','Bundi HO'],['tonk','Tonk HO'],['udaipur','Udaipur HO']];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Ajmer Region Campaign Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Dashboard sirf ginti (counts) lega. Customer ka naam/mobile browser tak jata hi nahi.
function getData() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('dash');
  if (hit) return JSON.parse(hit);
  const out = {};
  Object.keys(SOURCES).forEach(k => {
    const c = SOURCES[k];
    const sh = SpreadsheetApp.openById(c.id).getSheetByName(c.tab);
    if (!sh) throw new Error('Tab nahi mila: ' + c.tab + ' (' + k + ')');
    out[k] = summarize_(sh.getDataRange().getValues(), c);
  });
  cache.put('dash', JSON.stringify(out), 300); // 5 minute cache
  return out;
}

function has_(v) { return v !== '' && v !== null && v !== undefined; }
function dv_(x) {
  const t = String(x || '').trim().split(/\s+/)[0] || '';
  const r = t.charAt(0).toUpperCase() + t.slice(1).toLowerCase();
  return r === 'Bhiwarara' ? 'Bhilwara' : r;
}
function sb_(x) { return String(x || '').trim().replace(/\s*sub\s*division\s*$/i, '').trim(); }
function nd_(x) {
  const s = String(x || '').toLowerCase().replace(/[.\s]/g, '');
  for (const [k, n] of DBU_KEYS) if (s.indexOf(k) !== -1) return n;
  return null;
}
function agg_(rows) {
  const o = {};
  rows.forEach(r => { const a = o[r.d] = o[r.d] || [0, 0, 0]; a[0] += r.s || 0; a[1] += r.x; a[2] += r.s != null ? 1 : 0; });
  return Object.keys(o).sort().map(d => ({ d: d, s: o[d][2] ? o[d][0] : null, x: o[d][1] }));
}
function summarize_(values, cfg) {
  const head = values[0].map(h => String(h).trim().toLowerCase());
  const ix = k => head.findIndex(h => h.indexOf(k) !== -1);
  const iT = ix('timestamp'), iD = ix(cfg.div), iN = ix(cfg.unit), iS = ix(cfg.sup);
  if ([iT, iD, iN, iS].indexOf(-1) !== -1) throw new Error('Header nahi mila: ' + cfg.tab + ' / ' + cfg.unit);
  const sup = {}, cnt = {}, divOf = {}, tally = {}, dSup = {}, dCnt = {};
  for (let r = 1; r < values.length; r++) {
    const row = values[r], d = dv_(row[iD]);
    const name = cfg.mode === 'dbu' || cfg.mode === 'dbusticker' ? nd_(row[iN]) : sb_(row[iN]);
    if (cfg.mode === 'dbusticker') {
      if (has_(row[iS]) && !has_(row[iN])) { dSup[d] = (dSup[d] || 0) + Number(row[iS]); continue; }
      if (has_(row[iN]) && name) {
        cnt[name] = (cnt[name] || 0) + 1; dCnt[d] = (dCnt[d] || 0) + 1;
        const t = tally[name] = tally[name] || {}; t[d] = (t[d] || 0) + 1;
      }
      continue;
    }
    if (!name) continue;
    if (has_(row[iS]) && !has_(row[iT])) { sup[name] = Number(row[iS]); divOf[name] = d; }
    else if (has_(row[iT])) { cnt[name] = (cnt[name] || 0) + 1; if (!divOf[name]) divOf[name] = d; }
  }
  if (cfg.mode === 'dbusticker') {
    Object.keys(tally).forEach(n => { divOf[n] = Object.keys(tally[n]).sort((a, b) => tally[n][b] - tally[n][a])[0]; });
  }
  const names = Object.keys(cfg.mode === 'dbusticker' ? cnt : Object.assign({}, sup, cnt));
  const rows = names.map(n => ({ d: divOf[n], n: n, s: sup[n] != null ? sup[n] : null, x: cnt[n] || 0 }))
    .sort((a, b) => a.d < b.d ? -1 : a.d > b.d ? 1 : a.n < b.n ? -1 : a.n > b.n ? 1 : 0);
  const div = cfg.mode === 'dbusticker'
    ? Object.keys(Object.assign({}, dSup, dCnt)).sort().map(d => ({ d: d, s: dSup[d] != null ? dSup[d] : null, x: dCnt[d] || 0 }))
    : agg_(rows);
  return { div: div, rows: rows };
}
