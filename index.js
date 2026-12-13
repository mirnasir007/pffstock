const path = require('path');
require('dotenv').config({ path: path.join(__dirname, '.env') });
const crypto = require('crypto');
const express = require('express');
const multer = require('multer');
const cloudinary = require('cloudinary').v2;
const { sheets: sheetsApi, auth: googleAuth } = require('@googleapis/sheets');

const {
  GOOGLE_SHEET_ID, GOOGLE_SERVICE_ACCOUNT_EMAIL, GOOGLE_PRIVATE_KEY,
  GOOGLE_SHEET_TAB = 'PFF Stock',
  CLOUDINARY_CLOUD_NAME, CLOUDINARY_API_KEY, CLOUDINARY_API_SECRET,
  SHOPIFY_API_VERSION, SHOPIFY_SHOP_DOMAIN, SHOPIFY_ACCESS_TOKEN,
  AUTH_PASSWORD, AUTH_TOKEN_SECRET,
  FRONTEND_ORIGIN = 'https://mirnasir007.github.io',
  PORT = 3000,
} = process.env;

if (!AUTH_PASSWORD || !AUTH_TOKEN_SECRET || AUTH_TOKEN_SECRET.length < 32) {
  throw new Error('Set AUTH_PASSWORD and a random AUTH_TOKEN_SECRET of at least 32 characters.');
}
if (!GOOGLE_SHEET_ID || !GOOGLE_SERVICE_ACCOUNT_EMAIL || !GOOGLE_PRIVATE_KEY) {
  throw new Error('Set GOOGLE_SHEET_ID, GOOGLE_SERVICE_ACCOUNT_EMAIL and GOOGLE_PRIVATE_KEY.');
}

cloudinary.config({
  cloud_name: CLOUDINARY_CLOUD_NAME,
  api_key: CLOUDINARY_API_KEY,
  api_secret: CLOUDINARY_API_SECRET,
  secure: true,
});

const app = express();
app.set('trust proxy', 1);
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 10 * 1024 * 1024 } });
app.use(express.json());

// =====================================================================
//  Google Sheets storage (replaces the old Supabase `stock` table)
// =====================================================================
const COLUMNS = [
  'id', 'sku', 'product_name', 'brand', 'packet_no',
  'image_url', 'image_public_id', 'qty', 'variant', 'created_at',
];
const TEXT_COLUMNS = ['id', 'sku', 'product_name', 'brand', 'packet_no', 'image_url', 'image_public_id', 'variant'];
const CACHE_MS = 5000;

const privateKey = String(GOOGLE_PRIVATE_KEY).trim()
  .replace(/^["']|["']$/g, '')
  .replace(/\\n/g, '\n');
const sheets = sheetsApi({
  version: 'v4',
  auth: new googleAuth.JWT({
    email: GOOGLE_SERVICE_ACCOUNT_EMAIL,
    key: privateKey,
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  }),
});
const spreadsheetId = GOOGLE_SHEET_ID;
const tabRef = `'${GOOGLE_SHEET_TAB.replace(/'/g, "''")}'`;

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
async function gcall(fn) {
  for (let attempt = 0; ; attempt++) {
    try {
      return await fn();
    } catch (e) {
      const code = Number(e.code || e.status || e.response?.status);
      if (attempt < 2 && (code === 429 || code === 500 || code === 502 || code === 503)) {
        await sleep(1000 * (attempt + 1));
        continue;
      }
      throw e;
    }
  }
}

function colLetter(i) {
  let s = '';
  for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

// One queue so two requests never edit the sheet at the same moment
// (this is what keeps Qty correct when two Sale clicks arrive together).
let queue = Promise.resolve();
function withLock(fn) {
  const run = queue.then(fn, fn);
  queue = run.catch(() => {});
  return run;
}

// Make sure the tab exists and row 1 has every headline. Missing headlines are
// added automatically; headlines already there (in any order) are left alone.
let setupPromise = null;
function ensureSheet() {
  if (!setupPromise) {
    setupPromise = (async () => {
      const meta = await gcall(() => sheets.spreadsheets.get({
        spreadsheetId, fields: 'sheets.properties(sheetId,title)',
      }));
      let sheet = (meta.data.sheets || []).find((s) => s.properties.title === GOOGLE_SHEET_TAB);
      if (!sheet) {
        const added = await gcall(() => sheets.spreadsheets.batchUpdate({
          spreadsheetId,
          requestBody: { requests: [{ addSheet: { properties: { title: GOOGLE_SHEET_TAB } } }] },
        }));
        sheet = { properties: added.data.replies[0].addSheet.properties };
      }
      const sheetId = sheet.properties.sheetId;

      const head = await gcall(() => sheets.spreadsheets.values.get({
        spreadsheetId, range: `${tabRef}!1:1`,
      }));
      const names = (head.data.values?.[0] || []).map((v) => String(v).trim());
      let changed = false;
      for (const c of COLUMNS) {
        if (!names.includes(c)) { names.push(c); changed = true; }
      }
      if (changed) {
        await gcall(() => sheets.spreadsheets.values.update({
          spreadsheetId, range: `${tabRef}!A1:${colLetter(names.length - 1)}1`,
          valueInputOption: 'RAW', requestBody: { values: [names] },
        }));
      }
      const index = {};
      names.forEach((n, i) => { if (n && !(n in index)) index[n] = i; });

      // Cosmetic + safety (best effort): bold frozen header, text format so SKU "00123" keeps its zeros.
      try {
        const requests = [
          { updateSheetProperties: {
              properties: { sheetId, gridProperties: { frozenRowCount: 1 } },
              fields: 'gridProperties.frozenRowCount' } },
          { repeatCell: {
              range: { sheetId, startRowIndex: 0, endRowIndex: 1 },
              cell: { userEnteredFormat: { textFormat: { bold: true } } },
              fields: 'userEnteredFormat.textFormat.bold' } },
          ...TEXT_COLUMNS.map((c) => ({ repeatCell: {
              range: { sheetId, startRowIndex: 1, startColumnIndex: index[c], endColumnIndex: index[c] + 1 },
              cell: { userEnteredFormat: { numberFormat: { type: 'TEXT' } } },
              fields: 'userEnteredFormat.numberFormat' } })),
        ];
        await gcall(() => sheets.spreadsheets.batchUpdate({ spreadsheetId, requestBody: { requests } }));
      } catch (e) {
        console.warn('Sheet formatting skipped:', e.message);
      }
      return { sheetId, index, width: names.length };
    })().catch((e) => { setupPromise = null; throw e; });
  }
  return setupPromise;
}

function toItem(values, index, rowNumber) {
  const get = (c) => String(values[index[c]] ?? '').trim();
  return {
    id: get('id'),
    sku: get('sku'),
    product_name: get('product_name'),
    brand: get('brand'),
    packet_no: get('packet_no'),
    image_url: get('image_url'),
    image_public_id: get('image_public_id'),
    qty: parseInt(get('qty').replace(/[^\d-]/g, ''), 10) || 0,
    variant: get('variant'),
    created_at: get('created_at'),
    _row: rowNumber,
  };
}
const publicItem = ({ _row, ...item }) => item;
const createdTime = (i) => { const t = Date.parse(i.created_at); return Number.isFinite(t) ? t : 0; };

let cache = { rows: null, at: 0 };

// Read every stock row, newest first. Runs inside the queue.
async function readRows({ fresh = false } = {}) {
  if (!fresh && cache.rows && Date.now() - cache.at < CACHE_MS) return cache.rows;
  const { index, width } = await ensureSheet();
  const r = await gcall(() => sheets.spreadsheets.values.get({
    spreadsheetId, range: `${tabRef}!A2:${colLetter(width - 1)}`,
    valueRenderOption: 'FORMATTED_VALUE',
  }));
  const rows = [];
  const missingId = [];
  (r.data.values || []).forEach((vals, i) => {
    const item = toItem(vals, index, i + 2);
    if (!item.sku) return; // blank / unfinished row
    if (!item.id) { item.id = crypto.randomUUID(); missingId.push(item); }
    if (!item.created_at) { item.created_at = new Date(0).toISOString(); }
    rows.push(item);
  });
  // Rows typed by hand in the sheet get an id automatically.
  if (missingId.length) {
    await gcall(() => sheets.spreadsheets.values.batchUpdate({
      spreadsheetId,
      requestBody: {
        valueInputOption: 'RAW',
        data: missingId.map((it) => ({
          range: `${tabRef}!${colLetter(index.id)}${it._row}`, values: [[it.id]],
        })),
      },
    }));
  }
  rows.sort((a, b) => createdTime(b) - createdTime(a) || (a.id < b.id ? 1 : a.id > b.id ? -1 : 0));
  cache = { rows, at: Date.now() };
  return rows;
}

async function findRow(id) {
  const rows = await readRows({ fresh: true });
  const row = rows.find((r) => r.id === id);
  if (!row) { const e = new Error('Stock item not found'); e.status = 404; throw e; }
  return row;
}

async function writeCells(row, patch) {
  const { index } = await ensureSheet();
  await gcall(() => sheets.spreadsheets.values.batchUpdate({
    spreadsheetId,
    requestBody: {
      valueInputOption: 'RAW',
      data: Object.entries(patch).map(([col, value]) => ({
        range: `${tabRef}!${colLetter(index[col])}${row._row}`, values: [[value]],
      })),
    },
  }));
  Object.assign(row, patch); // the cached row stays in step with the sheet
  cache.at = Date.now();
}

async function appendRow(item) {
  const { index, width } = await ensureSheet();
  const values = new Array(width).fill('');
  for (const c of COLUMNS) values[index[c]] = item[c];
  const r = await gcall(() => sheets.spreadsheets.values.append({
    spreadsheetId, range: `${tabRef}!A1`,
    valueInputOption: 'RAW', insertDataOption: 'INSERT_ROWS',
    requestBody: { values: [values] },
  }));
  cache = { rows: null, at: 0 };
  return r;
}

async function deleteRow(row) {
  const { sheetId } = await ensureSheet();
  await gcall(() => sheets.spreadsheets.batchUpdate({
    spreadsheetId,
    requestBody: { requests: [{ deleteDimension: {
      range: { sheetId, dimension: 'ROWS', startIndex: row._row - 1, endIndex: row._row },
    } }] },
  }));
  cache = { rows: null, at: 0 };
}

const tokenLifetimeMs = 12 * 60 * 60 * 1000;
const loginWindowMs = 15 * 60 * 1000;
const maxLoginAttempts = 5;
const loginAttempts = new Map();

function createAuthToken() {
  const payload = Buffer.from(JSON.stringify({ exp: Date.now() + tokenLifetimeMs })).toString('base64url');
  const signature = crypto.createHmac('sha256', AUTH_TOKEN_SECRET).update(payload).digest('base64url');
  return `${payload}.${signature}`;
}

function isValidAuthToken(token) {
  const [payload, signature, extra] = String(token || '').split('.');
  if (!payload || !signature || extra) return false;
  const expected = crypto.createHmac('sha256', AUTH_TOKEN_SECRET).update(payload).digest();
  let actual;
  try {
    actual = Buffer.from(signature, 'base64url');
  } catch {
    return false;
  }
  if (actual.length !== expected.length || !crypto.timingSafeEqual(actual, expected)) return false;
  try {
    const claims = JSON.parse(Buffer.from(payload, 'base64url').toString('utf8'));
    return Number.isFinite(claims.exp) && claims.exp > Date.now();
  } catch {
    return false;
  }
}

function passwordMatches(input) {
  const candidate = Buffer.from(String(input || ''));
  const expected = Buffer.from(AUTH_PASSWORD);
  return candidate.length === expected.length && crypto.timingSafeEqual(candidate, expected);
}

app.get('/', (req, res) => res.type('text/plain').send('Server live'));

app.use('/api', (req, res, next) => {
  if (req.get('Origin') !== FRONTEND_ORIGIN) {
    return res.status(403).json({ error: 'This frontend is not allowed to use the API' });
  }
  res.setHeader('Access-Control-Allow-Origin', FRONTEND_ORIGIN);
  res.setHeader('Vary', 'Origin');
  res.setHeader('Access-Control-Allow-Methods', 'GET,POST,DELETE,OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type,Authorization');
  if (req.method === 'OPTIONS') return res.sendStatus(204);
  if (req.path === '/login' || req.path === '/health') return next();

  const authorization = req.get('Authorization') || '';
  const token = authorization.startsWith('Bearer ') ? authorization.slice(7) : '';
  if (!isValidAuthToken(token)) return res.status(401).json({ error: 'Login required' });
  next();
});

app.get('/api/health', (req, res) => res.json({ status: 'live' }));

app.post('/api/login', (req, res) => {
  const ip = req.ip;
  const now = Date.now();
  const previous = loginAttempts.get(ip);
  if (previous && previous.blockedUntil > now) {
    res.setHeader('Retry-After', Math.ceil((previous.blockedUntil - now) / 1000));
    return res.status(429).json({ error: 'Too many failed attempts. Try again later.' });
  }
  if (previous && now - previous.startedAt >= loginWindowMs) loginAttempts.delete(ip);

  if (!passwordMatches(req.body?.password)) {
    const current = loginAttempts.get(ip);
    const attempt = current && now - current.startedAt < loginWindowMs
      ? current
      : { count: 0, startedAt: now, blockedUntil: 0 };
    attempt.count++;
    if (attempt.count >= maxLoginAttempts) attempt.blockedUntil = now + loginWindowMs;
    loginAttempts.set(ip, attempt);
    if (attempt.blockedUntil) {
      res.setHeader('Retry-After', Math.ceil(loginWindowMs / 1000));
      return res.status(429).json({ error: 'Too many failed attempts. Try again later.' });
    }
    return res.status(401).json({ error: 'Incorrect password' });
  }

  loginAttempts.delete(ip);
  res.json({ token: createAuthToken() });
});

app.get('/api/auth/verify', (req, res) => res.json({ authenticated: true }));

const digits = (v) => String(v ?? '').replace(/\D/g, '');
const wrap = (fn) => (req, res) =>
  fn(req, res).catch((e) => {
    if (!(e.status < 500)) console.error(e);
    const code = Number(e.code || e.status || e.response?.status);
    let status = Number.isInteger(e.status) ? e.status : 500;
    let msg = e.message || 'Server error';
    if (code === 429) {
      msg = 'Google Sheets is busy (too many requests). Wait a minute and try again.';
    } else if (code === 403 || /does not have permission/i.test(msg)) {
      msg = `Google Sheets refused access. Share the sheet with ${GOOGLE_SERVICE_ACCOUNT_EMAIL} as Editor.`;
    } else if (code === 404 && !e.status || /Requested entity was not found/i.test(msg)) {
      msg = 'Google Sheet not found. Check GOOGLE_SHEET_ID in Render.';
      status = 500;
    } else if (/DECODER|PEM|invalid_grant|private key/i.test(msg)) {
      msg = 'Google login failed. Check GOOGLE_PRIVATE_KEY and GOOGLE_SERVICE_ACCOUNT_EMAIL in Render.';
    } else if (/Unable to parse range|Sheets API has not been used|SERVICE_DISABLED/i.test(msg)) {
      msg = /not been used|SERVICE_DISABLED/i.test(msg)
        ? 'Turn on the Google Sheets API for this Google Cloud project.'
        : `Tab "${GOOGLE_SHEET_TAB}" problem: ${msg}`;
    }
    res.status(status).json({ error: msg });
  });

async function shopifySearch(query, variables) {
  const r = await fetch(
    `https://${SHOPIFY_SHOP_DOMAIN}/admin/api/${SHOPIFY_API_VERSION}/graphql.json`,
    {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'X-Shopify-Access-Token': SHOPIFY_ACCESS_TOKEN,
      },
      body: JSON.stringify({ query, variables }),
    }
  );
  const j = await r.json();
  if (j.errors) throw new Error('Shopify: ' + JSON.stringify(j.errors));
  if (!r.ok) throw new Error(`Shopify request failed (${r.status})`);
  return j.data;
}

// Search SKU and Product Type together in one Shopify request.
async function shopifyLookup(searchText) {
  const query = `query($skuQuery:String!,$typeQuery:String!){
    exactSku:productVariants(first:100, query:$skuQuery){
      edges{ node{ sku title product{ id title productType vendor featuredImage{ url thumbnail:url(transform:{maxWidth:400}) } } } }
    }
    byType:products(first:20, query:$typeQuery){
      edges{ node{
        title productType vendor featuredImage{ url thumbnail:url(transform:{maxWidth:400}) }
        variants(first:10){ edges{ node{ sku title } } }
      } }
    }
  }`;
  const normalizedSearch = searchText.trim();
  const data = await shopifySearch(query, {
    skuQuery: `sku:${JSON.stringify(normalizedSearch)}`,
    typeQuery: `product_type:${JSON.stringify(normalizedSearch)}`,
  });

  const seen = new Set();
  const out = [];
  for (const { node } of data?.exactSku?.edges || []) {
    if ((node.sku || '').toLowerCase() !== normalizedSearch.toLowerCase()) continue;
    const p = node.product;
    if (seen.has(p.id)) continue; // one card per product, not per size/variant
    seen.add(p.id);
    out.push({
      sku: node.sku,
      title: p.title,
      variant_title: node.title === 'Default Title' ? '' : node.title,
      product_type: p.productType || '',
      vendor: p.vendor || '',
      image_url: p.featuredImage?.url || '',
      thumbnail_url: p.featuredImage?.thumbnail || p.featuredImage?.url || '',
    });
  }
  if (out.length) return out;

  for (const { node } of data?.byType?.edges || []) {
    const variants = node.variants?.edges || [];
    const variant = variants.find(({ node: item }) => item.sku) || variants[0];
    out.push({
      sku: variant?.node.sku || '',
      title: node.title,
      variant_title: variant?.node.title === 'Default Title' ? '' : variant?.node.title || '',
      product_type: node.productType || '',
      vendor: node.vendor || '',
      image_url: node.featuredImage?.url || '',
      thumbnail_url: node.featuredImage?.thumbnail || node.featuredImage?.url || '',
    });
  }
  return out;
}

app.get('/api/lookup', wrap(async (req, res) => {
  const searchText = String(req.query.q || '').trim();
  if (!searchText) return res.status(400).json({ error: 'Enter a SKU or Product Type' });
  if (searchText.length > 200) return res.status(400).json({ error: 'Search text is too long' });
  res.json({ products: await shopifyLookup(searchText) });
}));

// ---------- Stock list ----------
app.get('/api/stock', wrap(async (req, res) => {
  const q = String(req.query.q || '').trim().toLowerCase();
  const requestedLimit = Number.parseInt(String(req.query.limit || '50'), 10);
  const requestedOffset = Number.parseInt(String(req.query.offset || '0'), 10);
  if (!Number.isInteger(requestedLimit) || requestedLimit < 1 ||
      !Number.isInteger(requestedOffset) || requestedOffset < 0) {
    return res.status(400).json({ error: 'Invalid stock pagination parameters' });
  }
  const limit = Math.min(requestedLimit, 100);
  const rows = await withLock(() => readRows());
  const matches = q
    ? rows.filter((r) => [r.sku, r.product_name, r.brand].some((v) => v.toLowerCase().includes(q)))
    : rows;
  res.json({
    items: matches.slice(requestedOffset, requestedOffset + limit).map(publicItem),
    hasMore: matches.length > requestedOffset + limit,
  });
}));

// ---------- Add stock ----------
app.post('/api/stock', upload.single('image'), wrap(async (req, res) => {
  const sku = String(req.body.sku || '').trim();
  const product_name = String(req.body.product_name || '').trim(); // Shopify product type
  const brand = String(req.body.brand || '').trim(); // Shopify vendor
  const variant = String(req.body.variant || '').trim().toUpperCase();
  const packet_no = digits(req.body.packet_no);
  const qty = parseInt(digits(req.body.qty), 10);
  const image_url = String(req.body.image_url || '').trim();

  if (!sku) return res.status(400).json({ error: 'Enter a SKU' });
  if (!packet_no) return res.status(400).json({ error: 'Enter a Packet Number' });
  if (!qty || qty < 1) return res.status(400).json({ error: 'Enter a Qty' });

  const result = await withLock(async () => {
    // Same SKU + Product Type + Packet + Variant already saved -> just add to its Qty.
    // Same SKU with a different Product Type (or packet/variant) is saved as a NEW row.
    const rows = await readRows({ fresh: true });
    const existing = rows.find((r) =>
      r.sku === sku && r.product_name === product_name &&
      r.packet_no === packet_no && r.variant === variant);
    if (existing) {
      await writeCells(existing, { qty: existing.qty + qty, created_at: new Date().toISOString() });
      cache = { rows: null, at: 0 }; // order changed (moved to top)
      return { merged: true, item: publicItem(existing) };
    }

    let img = { url: '', public_id: '' };
    if (req.file) {
      img = await new Promise((resolve, reject) => {
        cloudinary.uploader
          .upload_stream({ folder: 'stock' }, (err, uploaded) =>
            err ? reject(err) : resolve({ url: uploaded.secure_url, public_id: uploaded.public_id }))
          .end(req.file.buffer);
      });
    } else if (image_url) {
      img = { url: image_url, public_id: '' };
    }

    const item = {
      id: crypto.randomUUID(), sku, product_name, brand, packet_no, qty, variant,
      image_url: img.url, image_public_id: img.public_id,
      created_at: new Date().toISOString(),
    };
    try {
      await appendRow(item);
    } catch (e) {
      if (img.public_id) await cloudinary.uploader.destroy(img.public_id).catch(() => {});
      throw e;
    }
    return { merged: false, item };
  });
  res.json(result);
}));

// ---------- Sale (-1) ----------
app.post('/api/stock/:id/sale', wrap(async (req, res) => {
  const item = await withLock(async () => {
    const row = await findRow(req.params.id);
    if (row.qty <= 0) { const e = new Error('Out of stock, cannot sell'); e.status = 400; throw e; }
    await writeCells(row, { qty: row.qty - 1 });
    return publicItem(row);
  });
  res.json(item);
}));

// ---------- Add (+qty only, never reduces) ----------
app.post('/api/stock/:id/add', wrap(async (req, res) => {
  const n = parseInt(digits(req.body.qty), 10);
  if (!n || n < 1) return res.status(400).json({ error: 'Enter a valid Qty (1 or more)' });
  const item = await withLock(async () => {
    const row = await findRow(req.params.id);
    await writeCells(row, { qty: row.qty + n });
    return publicItem(row);
  });
  res.json(item);
}));

// ---------- Delete (sheet row + Cloudinary image) ----------
app.delete('/api/stock/:id', wrap(async (req, res) => {
  await withLock(async () => {
    const row = await findRow(req.params.id);
    if (row.image_public_id) await cloudinary.uploader.destroy(row.image_public_id);
    await deleteRow(row);
  });
  res.json({ ok: true });
}));

app.listen(PORT, () => {
  console.log(`Stock app running: http://localhost:${PORT}`);
  // Create the tab + headlines right at startup so problems show in the Render logs early.
  ensureSheet()
    .then(() => console.log('Google Sheet ready'))
    .catch((e) => console.error('Google Sheet setup failed:', e.message));
});
