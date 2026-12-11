// Vercel serverless function: adds new rows to the DELIVERY, RETURN_ADJ, SOLD, BRANCH_MAP, MLR or STORE_COUNT tab of the Google Sheet (and can create the STORE_COUNT tab),
// and adds SKUs to the MAP tab (op 'mapsku', SKU columns only).
// Env vars: GOOGLE_CLIENT_EMAIL, GOOGLE_PRIVATE_KEY, SHEET_ID (default file), ACCESS_KEY, optional PRICE_TOKEN, optional EXTRA_SHEET_IDS (comma separated)
// PRICE_TOKEN confirms Portal Sales unit-price changes (a SOLD write with adjusted:true, or op 'checktoken'); when it is not set, ACCESS_KEY is used.
// The service account must be an Editor of EVERY Sheet listed here (share each Sheet with GOOGLE_CLIENT_EMAIL).
// The page sends the file it is working on as "sheet"; only IDs in this allow-list can be written (no "sheet" = SHEET_ID).
const SHEET_ALLOW = ['1xC82thASFGdFAn-Nudv_WMF-ltzoUgZsxiL0K_3vyZs'].concat((process.env.EXTRA_SHEET_IDS || '').split(',').map(x => x.trim()).filter(Boolean));
const crypto = require('crypto');
// Only these tabs can be written (the page cannot name any other tab). No "tab" in the request = DELIVERY (older pages).
//   need  = header names that must be in the header row (used to find it)
//   key   = (optional) columns that identify a row; a row whose key is already in the tab is skipped
const TABS = {
  DELIVERY: { need: ['ARTICLE', 'QUANTITY'] }, RETURN_ADJ: { need: ['ARTICLE', 'STORE CODE'] }, SOLD: { need: ['ARTICLE', 'CUST REF'] },
  BRANCH_MAP: { need: ['SQBS BRANCH'], key: ['SQBS BRANCH'] },
  MLR: { need: ['REFERENCE NO'], key: ['REFERENCE NO', 'BRANCH CODE', 'CODE'] },
  // Portal Sales: a store's count sheet (Inventory Report) per month: one row per site, style, color and size with its balance / movement
  STORE_COUNT: { need: ['SITE', 'STYLE'], key: ['YEAR', 'MONTH', 'SITE', 'STYLE', 'COLOR', 'SIZE'] }
};
// Tabs the page may create (op 'createtab'), with their heading row.
const CREATE = { STORE_COUNT: ['YEAR', 'MONTH', 'SITE', 'STORE CODE', 'STYLE', 'COLOR', 'SIZE', 'ARTICLE', 'DESCRIPTION', 'SAP DESCRIPTION', 'BEG', 'DELIVERY', 'SOLD', 'RETURNED', 'EXCHANGED', 'PULLED OUT', 'END INV', 'SOURCE'] };
// MAP: the only cells the page may change are SKU cells in these columns (M or O for Sports Central) (SM stores H:J, Sports Central M or O).
const MAP_SKU = { SM: ['H', 'I', 'J'], SC: ['M', 'O'] }, MAP_CI = { H: 7, I: 8, J: 9, M: 12, O: 14 };

const up = v => String(v == null ? '' : v).trim().toUpperCase();
const art = v => String(v == null ? '' : v).replace(/[\u200B-\u200D\uFEFF]/g, '').replace(/\u00A0/g, ' ').trim().toUpperCase();
const z = v => up(v).replace(/^0+(?=\d)/, '');
const canon = v => up(v).replace(/[^A-Z0-9]/g, '');
const qn = v => { const n = parseFloat(String(v == null ? '' : v).replace(/,/g, '')); return isFinite(n) ? String(Math.round(n * 1000) / 1000) : up(v); };
const b64u = x => Buffer.from(x).toString('base64').replace(/=/g, '').replace(/\+/g, '-').replace(/\//g, '_');
const trimEnd = a => { a = a.slice(); while (a.length && a[a.length - 1] === '') a.pop(); return a; };
function colLetter(i) { let n = i + 1, s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

async function accessToken() {
  const now = Math.floor(Date.now() / 1000);
  const head = b64u(JSON.stringify({ alg: 'RS256', typ: 'JWT' }));
  const claim = b64u(JSON.stringify({
    iss: process.env.GOOGLE_CLIENT_EMAIL,
    scope: 'https://www.googleapis.com/auth/spreadsheets',
    aud: 'https://oauth2.googleapis.com/token',
    iat: now, exp: now + 3600
  }));
  const key = (process.env.GOOGLE_PRIVATE_KEY || '').replace(/\\n/g, '\n');
  const sig = crypto.createSign('RSA-SHA256').update(head + '.' + claim).sign(key);
  const r = await fetch('https://oauth2.googleapis.com/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: 'grant_type=' + encodeURIComponent('urn:ietf:params:oauth:grant-type:jwt-bearer') + '&assertion=' + encodeURIComponent(head + '.' + claim + '.' + b64u(sig))
  });
  const j = await r.json();
  if (!j.access_token) throw new Error('Google sign-in failed: ' + (j.error_description || j.error || 'unknown'));
  return j.access_token;
}

async function g(url, tok, opt) {
  const r = await fetch(url, Object.assign({ headers: { Authorization: 'Bearer ' + tok, 'Content-Type': 'application/json' } }, opt || {}));
  const j = await r.json();
  if (!r.ok) throw new Error((j.error && j.error.message) || ('Google error ' + r.status));
  return j;
}

// Keep ID-like columns as text and never let a pasted cell become a formula.
const TEXT_COLS = ['ARTICLE', 'ITEM', 'MATDOC', 'CUSTOMER', 'SITE', 'SLOC', 'LCTN', 'VENDOR', 'COSTCTR', 'GLACCT', 'STORECODE', 'SALESDOC', 'SALESDOCUMENT', 'DOCREF', 'BRANCHCODE', 'MLRBRANCHCODE', 'STYLE', 'COLOR'];
function safeCell(v, colName) {
  if (typeof v !== 'string') return v == null ? '' : v;
  if (/^[=@]/.test(v)) return "'" + v;
  if (TEXT_COLS.indexOf(canon(colName)) !== -1 && /^0\d+$/.test(v)) return "'" + v;
  return v;
}

/** The Sheet this request writes to: the one the page sent, if allowed, else SHEET_ID. Returns '' when not allowed. */
function sheetOf(body) {
  const S = body.sheet == null || body.sheet === '' ? process.env.SHEET_ID : String(body.sheet);
  return S === process.env.SHEET_ID || SHEET_ALLOW.indexOf(S) !== -1 ? S : '';
}
/** Adds SKUs to the MAP tab: one item = { article, type: 'SM' | 'SC', sku }. Goes in the first empty SKU cell of that article's row. */
async function mapSku(body, res) {
  const SHEET = sheetOf(body); if (!SHEET) return res.status(400).json({ ok: false, error: 'This Google Sheet is not allowed for writing.' });
  const items = Array.isArray(body.items) ? body.items : [];
  if (!items.length || items.length > 200) return res.status(400).json({ ok: false, error: 'Send between 1 and 200 SKUs' });
  const tok = await accessToken(), base = 'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(SHEET);
  const mp = await g(base + '/values/' + encodeURIComponent('MAP!A:O') + '?valueRenderOption=FORMATTED_VALUE', tok), mv = mp.values || [], rowOf = Object.create(null);
  mv.forEach((r, i) => { const k = canon(r[0]); if (i > 0 && k && rowOf[k] === undefined) rowOf[k] = i; });
  const empty = v => ['', '0', '0.0', '-'].indexOf(String(v == null ? '' : v).trim()) !== -1, data = [], results = [];
  items.forEach(it => {
    const type = it.type === 'SC' ? 'SC' : it.type === 'SM' ? 'SM' : '', sku = String(it.sku == null ? '' : it.sku).trim(), ri = rowOf[canon(it.article)];
    if (!type) { results.push({ ok: false, article: it.article, error: 'Type must be SM or SC' }); return; }
    if (!/^[A-Za-z0-9-]{3,24}$/.test(sku)) { results.push({ ok: false, article: it.article, error: 'SKU "' + sku + '" is not valid' }); return; }
    if (ri === undefined) { results.push({ ok: false, article: it.article, error: 'Article not found in MAP' }); return; }
    const row = mv[ri] || [], cols = MAP_SKU[type];
    if (cols.some(c => z(row[MAP_CI[c]]) === z(sku))) { results.push({ ok: true, article: it.article, already: true }); return; }
    const free = cols.find(c => empty(row[MAP_CI[c]]));
    if (!free) { results.push({ ok: false, article: it.article, error: 'No free SKU column for ' + type + ' (' + cols.join(', ') + ' are all used)' }); return; }
    row[MAP_CI[free]] = sku; mv[ri] = row;
    data.push({ range: 'MAP!' + free + (ri + 1), values: [[/^0\d+$/.test(sku) ? "'" + sku : sku]] });
    results.push({ ok: true, article: it.article, column: free, row: ri + 1 });
  });
  if (data.length) await g(base + '/values:batchUpdate', tok, { method: 'POST', body: JSON.stringify({ valueInputOption: 'USER_ENTERED', data }) });
  return res.status(200).json({ ok: true, results });
}

module.exports = async (req, res) => {
  res.setHeader('Cache-Control', 'no-store');
  try {
    if (req.method !== 'POST') return res.status(405).json({ ok: false, error: 'Use POST' });
    if (!process.env.ACCESS_KEY) return res.status(500).json({ ok: false, error: 'ACCESS_KEY is not set on the server' });
    if (req.headers['x-access-key'] !== process.env.ACCESS_KEY) return res.status(401).json({ ok: false, error: 'Wrong access key' });
    if (!process.env.SHEET_ID || !process.env.GOOGLE_CLIENT_EMAIL || !process.env.GOOGLE_PRIVATE_KEY)
      return res.status(500).json({ ok: false, error: 'Server settings missing (SHEET_ID / GOOGLE_CLIENT_EMAIL / GOOGLE_PRIVATE_KEY)' });

    const body = typeof req.body === 'string' ? JSON.parse(req.body) : (req.body || {});
    const same = (x, y) => { const A = Buffer.from(String(x == null ? '' : x)), B = Buffer.from(String(y == null ? '' : y)); return A.length === B.length && crypto.timingSafeEqual(A, B); };
    const adjOk = same(body.adjToken, process.env.PRICE_TOKEN || process.env.ACCESS_KEY);
    if (body.op === 'checktoken') return adjOk ? res.status(200).json({ ok: true }) : res.status(403).json({ ok: false, error: 'Wrong price adjustment token.' });
    if (body.adjusted && !adjOk) return res.status(403).json({ ok: false, error: 'Wrong price adjustment token. Nothing was added.' });
    if (body.op === 'createtab') {
      const name = String(body.tab == null ? '' : body.tab);
      if (!Object.prototype.hasOwnProperty.call(CREATE, name)) return res.status(400).json({ ok: false, error: 'This tab cannot be created: ' + name });
      const SH = sheetOf(body); if (!SH) return res.status(400).json({ ok: false, error: 'This Google Sheet is not allowed for writing.' });
      const tk = await accessToken(), bs = 'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(SH);
      const mt = await g(bs + '?fields=sheets.properties(sheetId,title)', tk);
      if ((mt.sheets || []).some(s => s.properties.title === name)) return res.status(200).json({ ok: true, created: false, header: CREATE[name] });
      await g(bs + ':batchUpdate', tk, { method: 'POST', body: JSON.stringify({ requests: [{ addSheet: { properties: { title: name, gridProperties: { frozenRowCount: 1 } } } }] }) });
      const rg = name + '!A1';
      await g(bs + '/values/' + encodeURIComponent(rg) + '?valueInputOption=USER_ENTERED', tk, { method: 'PUT', body: JSON.stringify({ range: rg, majorDimension: 'ROWS', values: [CREATE[name]] }) });
      return res.status(200).json({ ok: true, created: true, header: CREATE[name] });
    }
    if (body.op === 'mapsku') return await mapSku(body, res);
    const TAB = body.tab == null ? 'DELIVERY' : String(body.tab);
    if (!Object.prototype.hasOwnProperty.call(TABS, TAB)) return res.status(400).json({ ok: false, error: 'This tab cannot be written: ' + TAB });
    const rows = body.rows, header = body.header;
    if (!Array.isArray(rows) || !rows.length || rows.length > 2000 || !Array.isArray(header) || !header.length)
      return res.status(400).json({ ok: false, error: 'Send between 1 and 2000 rows with the header' });
    if (rows.some(r => !Array.isArray(r) || r.length !== header.length))
      return res.status(400).json({ ok: false, error: 'Row length does not match the header' });

    const SHEET = sheetOf(body); if (!SHEET) return res.status(400).json({ ok: false, error: 'This Google Sheet is not allowed for writing.' });
    const tok = await accessToken();
    const base = 'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(SHEET);

    // 1. Find and verify the header row of the tab.
    const top = await g(base + '/values/' + encodeURIComponent(TAB + '!1:15') + '?valueRenderOption=FORMATTED_VALUE', tok);
    const tv = top.values || []; let hi = -1;
    for (let i = 0; i < tv.length; i++) { const u = (tv[i] || []).map(up); if (TABS[TAB].need.every(h => u.some(x => x === h || x.startsWith(h + ' (')))) { hi = i; break; } }
    if (hi < 0) return res.status(409).json({ ok: false, error: 'Header row not found in the ' + TAB + ' tab' });
    const sh = trimEnd(tv[hi].map(up)), ch = trimEnd(header.map(up));
    if (sh.join('|') !== ch.join('|')) return res.status(409).json({ ok: false, error: 'The ' + TAB + ' header changed. Click Refresh in the app and try again.' });

    let lastRow, add = [], skipped = 0;
    if (TABS[TAB].key) {
      // Tabs with their own key columns (BRANCH_MAP, MLR): skip a row whose key is already there.
      const keyNames = TABS[TAB].key, ki = keyNames.map(n => sh.findIndex(x => x === n || x.startsWith(n + ' (')));
      if (ki.some(i => i < 0)) return res.status(409).json({ ok: false, error: 'The ' + TAB + ' tab needs the columns: ' + keyNames.join(', ') });
      const qk = ki.map(i => 'ranges=' + encodeURIComponent(TAB + '!' + colLetter(i) + ':' + colLetter(i))).join('&');
      const bk = await g(base + '/values:batchGet?' + qk + '&valueRenderOption=FORMATTED_VALUE', tok);
      const cv = ki.map((i, n) => (bk.valueRanges[n] && bk.valueRanges[n].values) || []);
      lastRow = Math.max(hi + 1, ...cv.map(c => c.length));
      const kz = v => canon(v).replace(/^0+(?=\d)/, ''), seenK = new Set();
      for (let r = hi + 1; r < lastRow; r++) {
        const parts = cv.map(c => (c[r] && c[r][0] != null ? c[r][0] : ''));
        if (parts.every(p => String(p).trim() === '')) continue;
        seenK.add(parts.map(kz).join('|'));
      }
      rows.forEach(r => {
        const k = ki.map(i => kz(r[i])).join('|');
        if (seenK.has(k)) { skipped++; return; }
        seenK.add(k); add.push(r.map((v, c) => safeCell(v, sh[c])));
      });
    } else {
    // 2. Read the key columns to find the last used row and the existing documents.
    //    DELIVERY: key = Mat. Doc. + Item + article. RETURN_ADJ: key = Sales Doc + article + qty (the tab has no item column).
    const find = names => sh.findIndex(h => names.indexOf(canon(h)) !== -1);
    const isRet = TAB === 'RETURN_ADJ';
    const iA = sh.indexOf('ARTICLE');
    const iM = isRet ? find(['SALESDOC', 'SALESDOCUMENT', 'MATDOC', 'MATERIALDOCUMENT']) : sh.indexOf('MAT. DOC.');
    const iI = isRet ? -1 : sh.indexOf('ITEM');
    const iQ = isRet ? find(['QTY', 'QUANTITY']) : -1;
    const idx = [iA]; if (iM >= 0) idx.push(iM); if (iI >= 0) idx.push(iI); if (iQ >= 0) idx.push(iQ);
    const qs = idx.map(i => 'ranges=' + encodeURIComponent(TAB + '!' + colLetter(i) + ':' + colLetter(i))).join('&');
    const bg = await g(base + '/values:batchGet?' + qs + '&valueRenderOption=FORMATTED_VALUE', tok);
    const colv = {}; idx.forEach((i, n) => { colv[i] = (bg.valueRanges[n] && bg.valueRanges[n].values) || []; });
    const cell = (i, r) => { const row = colv[i] && colv[i][r]; return row && row[0] != null ? row[0] : ''; };
    lastRow = Math.max(colv[iA].length, hi + 1);
    const seen = new Set(), cnt = Object.create(null);
    const keyOf = (get, m, ra) => isRet ? z(m) + '|' + art(ra) + '|' + qn(get(iQ)) : z(m) + '|' + (iI >= 0 ? z(get(iI)) : '') + '|' + art(ra);
    if (iM >= 0) for (let r = hi + 1; r < lastRow; r++) {
      const m = cell(iM, r); if (String(m).trim() === '') continue;
      const k = keyOf(c => cell(c, r), m, cell(iA, r));
      if (isRet) cnt[k] = (cnt[k] || 0) + 1; else seen.add(k);
    }

    // 3. Drop rows that are already there (or repeated in this request).
    //    RETURN_ADJ counts: a document line already in the tab uses up one matching incoming line.
    rows.forEach(r => {
      const m = iM >= 0 ? r[iM] : '';
      if (iM >= 0 && String(m == null ? '' : m).trim() !== '') {
        const k = keyOf(c => r[c], m, r[iA]);
        if (isRet) { if (cnt[k] > 0) { cnt[k]--; skipped++; return; } }
        else { if (seen.has(k)) { skipped++; return; } seen.add(k); }
      }
      add.push(r.map((v, c) => safeCell(v, sh[c])));
    });
    }
    if (!add.length) return res.status(200).json({ ok: true, added: 0, skipped, firstRow: null });

    // 4. Make sure the tab has enough rows.
    const meta = await g(base + '?fields=sheets.properties(sheetId,title,gridProperties.rowCount)', tok);
    const sheet = (meta.sheets || []).map(s => s.properties).find(p => p.title === TAB);
    if (!sheet) return res.status(409).json({ ok: false, error: TAB + ' tab not found' });
    const need = lastRow + add.length;
    if (need > sheet.gridProperties.rowCount) {
      await g(base + ':batchUpdate', tok, { method: 'POST', body: JSON.stringify({ requests: [{ appendDimension: { sheetId: sheet.sheetId, dimension: 'ROWS', length: need - sheet.gridProperties.rowCount } }] }) });
    }

    // 5. Write below the last used row.
    const range = TAB + '!A' + (lastRow + 1);
    await g(base + '/values/' + encodeURIComponent(range) + '?valueInputOption=USER_ENTERED', tok, { method: 'PUT', body: JSON.stringify({ range, majorDimension: 'ROWS', values: add }) });
    res.status(200).json({ ok: true, added: add.length, skipped, firstRow: lastRow + 1 });
  } catch (e) {
    res.status(500).json({ ok: false, error: e.message });
  }
};
