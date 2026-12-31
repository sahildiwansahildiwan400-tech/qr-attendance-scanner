const express = require('express');
const QRCode = require('qrcode');
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');
const os = require('os');
const crypto = require('crypto');

const app = express();
const PORT = Number(process.env.PORT) || 3000;
const IS_VERCEL = Boolean(process.env.VERCEL);

const DATA_DIR = IS_VERCEL ? '/tmp/qr-attendance-data' : path.join(__dirname, 'data');
const RECORDS_FILE = path.join(DATA_DIR, 'attendance.json');
const CSV_FILE = path.join(DATA_DIR, 'attendance.csv');
const SETTINGS_FILE = path.join(DATA_DIR, 'settings.json');
const PUBLIC_DIR = path.join(__dirname, 'public');

// Optional Vercel Blob private store (auto-linked via BLOB_STORE_ID / BLOB_READ_WRITE_TOKEN)
let blobSdk = null;
const HAS_BLOB = Boolean(process.env.BLOB_STORE_ID || process.env.BLOB_READ_WRITE_TOKEN);
if (HAS_BLOB) {
  try {
    blobSdk = require('@vercel/blob');
  } catch (err) {
    console.warn('Vercel Blob initialization skipped:', err.message);
  }
}

// Optional Upstash Redis for permanent storage on Vercel
let redisClient = null;
const REDIS_URL = process.env.UPSTASH_REDIS_REST_URL || process.env.KV_REST_API_URL || '';
const REDIS_TOKEN = process.env.UPSTASH_REDIS_REST_TOKEN || process.env.KV_REST_API_TOKEN || '';
const REDIS_RECORDS_KEY = 'qr_attendance:records';
const REDIS_SETTINGS_KEY = 'qr_attendance:settings';

if (REDIS_URL && REDIS_TOKEN) {
  try {
    const { Redis } = require('@upstash/redis');
    redisClient = new Redis({ url: REDIS_URL, token: REDIS_TOKEN });
  } catch (err) {
    console.warn('Redis initialization skipped:', err.message);
  }
}

const DEFAULT_DOMAINS = [
  'Data Analysis',
  'Web Development',
  'App Development',
  'AI / ML / Data Science',
  'UI / UX Design',
  'Cyber Security',
  'Cloud / DevOps',
  'Digital Marketing',
  'Finance / Accounts',
  'HR / Management',
  'Sales / Operations',
  'Student / Volunteer'
];

const DEFAULT_SETTINGS = {
  eventName: 'Attendance Sheet',
  customUrl: '',
  googleSheetUrl: (process.env.GOOGLE_SHEET_URL || '').trim(),
  allowDuplicates: false,
  domains: DEFAULT_DOMAINS
};

function getActiveGoogleSheetUrl(settings) {
  const envUrl = (process.env.GOOGLE_SHEET_URL || '').trim();
  const cfgUrl = (settings && settings.googleSheetUrl ? settings.googleSheetUrl : '').trim();
  const candidate = envUrl || cfgUrl;
  return candidate && isSafeHttpUrl(candidate) ? candidate : '';
}

const BLOB_RECORDS_PREFIX = 'records/';
const BLOB_SETTINGS_PATH = 'config/settings.json';

function getStorageMode(settings) {
  if (redisClient) return 'redis';
  if (blobSdk) return 'blob';
  if (getActiveGoogleSheetUrl(settings)) return 'google-sheet';
  if (IS_VERCEL) return 'tmp';
  return 'local-file';
}

async function blobReadJson(pathname) {
  const result = await blobSdk.get(pathname, { access: 'private', useCache: false });
  if (!result || result.statusCode !== 200 || !result.stream) return null;
  const text = await new Response(result.stream).text();
  return JSON.parse(text);
}

async function blobWriteJson(pathname, data) {
  await blobSdk.put(pathname, JSON.stringify(data), {
    access: 'private',
    contentType: 'application/json',
    addRandomSuffix: false,
    allowOverwrite: true
  });
}

async function blobListAllRecordPathnames() {
  const pathnames = [];
  let cursor = undefined;
  do {
    const page = await blobSdk.list({
      prefix: BLOB_RECORDS_PREFIX,
      limit: 1000,
      cursor
    });
    for (const item of page.blobs || []) {
      if (item.pathname && item.pathname.endsWith('.json')) {
        pathnames.push(item.pathname);
      }
    }
    cursor = page.hasMore ? page.cursor : undefined;
  } while (cursor);
  return pathnames;
}

async function blobGetAllRecords() {
  const pathnames = await blobListAllRecordPathnames();
  if (pathnames.length === 0) return [];
  const items = await Promise.all(
    pathnames.map(async p => {
      try {
        return await blobReadJson(p);
      } catch (err) {
        console.warn('Blob read skip:', p, err.message);
        return null;
      }
    })
  );
  return items
    .filter(r => r && r.id && r.name)
    .sort((a, b) => String(a.isoTime || '').localeCompare(String(b.isoTime || '')));
}

async function sheetGetRecords(sheetUrl) {
  const sep = sheetUrl.includes('?') ? '&' : '?';
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 9000);
  try {
    const res = await fetch(`${sheetUrl}${sep}action=list`, {
      method: 'GET',
      redirect: 'follow',
      signal: controller.signal,
      cache: 'no-store'
    });
    const text = await res.text();
    const data = JSON.parse(text);
    if (data && Array.isArray(data.records)) {
      return { ok: true, records: data.records };
    }
    return { ok: false, error: data?.error || 'Google Sheet did not return records array' };
  } catch (err) {
    return { ok: false, error: err.message };
  } finally {
    clearTimeout(timer);
  }
}

async function sheetPostAction(sheetUrl, payload) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 9000);
  try {
    const res = await fetch(sheetUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
      redirect: 'follow',
      signal: controller.signal
    });
    const text = await res.text();
    try {
      const data = JSON.parse(text);
      return { sent: res.ok && data.ok !== false, data, status: res.status };
    } catch {
      return { sent: res.ok, status: res.status };
    }
  } catch (err) {
    return { sent: false, error: err.message };
  } finally {
    clearTimeout(timer);
  }
}

function ensureLocalStorage() {
  try {
    if (!fs.existsSync(DATA_DIR)) {
      fs.mkdirSync(DATA_DIR, { recursive: true });
    }
    if (!fs.existsSync(RECORDS_FILE)) {
      fs.writeFileSync(RECORDS_FILE, '[]', 'utf8');
    }
    if (!fs.existsSync(SETTINGS_FILE)) {
      fs.writeFileSync(SETTINGS_FILE, JSON.stringify(DEFAULT_SETTINGS, null, 2), 'utf8');
    }
  } catch (err) {
    console.warn('Storage init warning:', err.message);
  }
}

function sanitizeSpreadsheetCell(value) {
  const str = String(value ?? '').replace(/\r?\n/g, ' ').trim();
  if (/^[=+\-@\t\r]/.test(str)) {
    return "'" + str;
  }
  return str;
}

function escapeCsvCell(value) {
  const safe = sanitizeSpreadsheetCell(value);
  return `"${safe.replace(/"/g, '""')}"`;
}

function buildCsvString(records) {
  const headers = ['Sr No', 'Name', 'Domain', 'Date', 'Time', 'Status', 'Source', 'Submitted At (ISO)'];
  const lines = [headers.map(escapeCsvCell).join(',')];
  records.forEach((rec, idx) => {
    lines.push([
      idx + 1,
      rec.name,
      rec.domain,
      rec.date,
      rec.time,
      rec.status || 'Present',
      rec.source || 'QR Scan',
      rec.isoTime
    ].map(escapeCsvCell).join(','));
  });
  return '\uFEFF' + lines.join('\r\n');
}

function syncLocalCsv(records) {
  if (IS_VERCEL) return;
  try {
    fs.writeFileSync(CSV_FILE, buildCsvString(records), 'utf8');
  } catch (err) {
    console.warn('CSV sync warning:', err.message);
  }
}

async function getRecords(settingsOverride) {
  if (redisClient) {
    try {
      const data = await redisClient.get(REDIS_RECORDS_KEY);
      if (Array.isArray(data)) return data;
      if (typeof data === 'string') {
        const parsed = JSON.parse(data);
        return Array.isArray(parsed) ? parsed : [];
      }
      return [];
    } catch (err) {
      console.error('Redis read records error:', err.message);
      return [];
    }
  }
  if (blobSdk) {
    try {
      return await blobGetAllRecords();
    } catch (err) {
      console.error('Blob read records error:', err.message);
      return [];
    }
  }
  const settings = settingsOverride || await getSettings();
  const sheetUrl = getActiveGoogleSheetUrl(settings);
  if (sheetUrl) {
    const result = await sheetGetRecords(sheetUrl);
    if (result.ok) {
      return result.records;
    }
    console.warn('Google Sheet read fallback:', result.error);
  }
  ensureLocalStorage();
  try {
    const raw = fs.readFileSync(RECORDS_FILE, 'utf8');
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

async function saveRecords(records) {
  if (redisClient) {
    await redisClient.set(REDIS_RECORDS_KEY, records);
    return;
  }
  ensureLocalStorage();
  const tmp = RECORDS_FILE + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(records, null, 2), 'utf8');
  fs.renameSync(tmp, RECORDS_FILE);
  syncLocalCsv(records);
}

async function getSettings() {
  let rawSettings = null;
  if (redisClient) {
    try {
      const data = await redisClient.get(REDIS_SETTINGS_KEY);
      rawSettings = typeof data === 'string' ? JSON.parse(data) : data;
    } catch (err) {
      console.error('Redis read settings error:', err.message);
    }
  } else if (blobSdk) {
    try {
      rawSettings = await blobReadJson(BLOB_SETTINGS_PATH);
    } catch (err) {
      rawSettings = null;
    }
  } else {
    ensureLocalStorage();
    try {
      rawSettings = JSON.parse(fs.readFileSync(SETTINGS_FILE, 'utf8'));
    } catch {
      rawSettings = null;
    }
  }
  const merged = { ...DEFAULT_SETTINGS, ...(rawSettings || {}) };
  if (!merged.googleSheetUrl && process.env.GOOGLE_SHEET_URL) {
    merged.googleSheetUrl = process.env.GOOGLE_SHEET_URL;
  }
  merged.domains = Array.isArray(merged.domains) && merged.domains.length
    ? merged.domains
    : DEFAULT_DOMAINS;
  return merged;
}

async function saveSettings(settings) {
  if (redisClient) {
    await redisClient.set(REDIS_SETTINGS_KEY, settings);
    return;
  }
  if (blobSdk) {
    await blobWriteJson(BLOB_SETTINGS_PATH, settings);
    return;
  }
  ensureLocalStorage();
  fs.writeFileSync(SETTINGS_FILE, JSON.stringify(settings, null, 2), 'utf8');
}

function getLocalIPv4Addresses() {
  if (IS_VERCEL) return [];
  const interfaces = os.networkInterfaces();
  const candidates = [];
  for (const [name, list] of Object.entries(interfaces)) {
    if (!list) continue;
    for (const info of list) {
      if (info.family !== 'IPv4' || info.internal) continue;
      if (info.address.startsWith('169.254.')) continue;
      const lowerName = name.toLowerCase();
      let priority = 50;
      if (/wi-?fi|wlan|wireless/.test(lowerName)) priority = 100;
      else if (/ethernet|eth|en\d/.test(lowerName)) priority = 80;
      if (/vethernet|virtual|vmware|vbox|docker|wsl|hyper-v|loopback|tunnel|tap|tun/.test(lowerName)) {
        priority = 10;
      }
      if (info.address.startsWith('192.168.')) priority += 15;
      else if (info.address.startsWith('10.')) priority += 10;
      candidates.push({ name, address: info.address, priority });
    }
  }
  candidates.sort((a, b) => b.priority - a.priority);
  return candidates;
}

function getBestScanBaseUrl(settings, req) {
  const custom = (settings.customUrl || '').trim().replace(/\/+$/, '');
  if (custom && /^https?:\/\//i.test(custom)) {
    return { baseUrl: custom, mode: 'custom' };
  }

  // Auto-detect deployed public HTTPS origin on Vercel or reverse proxy
  if (req) {
    const fwdHost = String(req.headers['x-forwarded-host'] || req.headers.host || '').split(',')[0].trim();
    const fwdProto = String(req.headers['x-forwarded-proto'] || req.protocol || 'https').split(',')[0].trim();
    const isLocalHost = /^localhost(:\d+)?$|^127\.0\.0\.1(:\d+)?$/i.test(fwdHost);
    if (fwdHost && (IS_VERCEL || !isLocalHost)) {
      return { baseUrl: `${fwdProto}://${fwdHost}`, mode: IS_VERCEL ? 'vercel' : 'host' };
    }
  }

  const ips = getLocalIPv4Addresses();
  if (ips.length > 0) {
    return { baseUrl: `http://${ips[0].address}:${PORT}`, mode: 'lan' };
  }
  return { baseUrl: `http://localhost:${PORT}`, mode: 'localhost' };
}

function getDateParts(now = new Date()) {
  const tz = process.env.ATTENDANCE_TZ || 'Asia/Kolkata';
  const dateFmt = new Intl.DateTimeFormat('en-CA', {
    timeZone: tz,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit'
  });
  const timeFmt = new Intl.DateTimeFormat('en-IN', {
    timeZone: tz,
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
    hour12: true
  });
  return {
    date: dateFmt.format(now),
    time: timeFmt.format(now),
    isoTime: now.toISOString()
  };
}

function isSafeHttpUrl(raw) {
  try {
    const parsed = new URL(raw);
    return parsed.protocol === 'http:' || parsed.protocol === 'https:';
  } catch {
    return false;
  }
}

function computeStats(records) {
  const { date: today } = getDateParts();
  const domainCounts = {};
  let todayCount = 0;

  for (const rec of records) {
    if (rec.date === today) todayCount++;
    const key = (rec.domain || 'Other').trim();
    domainCounts[key] = (domainCounts[key] || 0) + 1;
  }

  const topDomains = Object.entries(domainCounts)
    .map(([domain, count]) => ({ domain, count }))
    .sort((a, b) => b.count - a.count);

  const latest = records.length > 0 ? records[records.length - 1] : null;

  return {
    total: records.length,
    today: todayCount,
    uniqueDomains: topDomains.length,
    domainBreakdown: topDomains,
    latest,
    todayDate: today
  };
}

async function forwardToGoogleSheet(sheetUrl, record, eventName) {
  if (!sheetUrl || !isSafeHttpUrl(sheetUrl)) return { sent: false };
  try {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 6000);
    const response = await fetch(sheetUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        eventName,
        id: record.id,
        name: record.name,
        domain: record.domain,
        date: record.date,
        time: record.time,
        status: record.status,
        source: record.source,
        isoTime: record.isoTime
      }),
      signal: controller.signal,
      redirect: 'follow'
    });
    clearTimeout(timer);
    return { sent: response.ok, status: response.status };
  } catch (err) {
    return { sent: false, error: err.message };
  }
}

// Middleware
app.use(express.json({ limit: '64kb' }));
app.use((req, res, next) => {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  next();
});
app.use(express.static(PUBLIC_DIR));

// Clean routes
app.get('/health', async (req, res) => {
  const settings = await getSettings();
  res.json({ ok: true, storageMode: getStorageMode(settings), isVercel: IS_VERCEL });
});

app.get('/api/apps-script', (req, res) => {
  try {
    const code = fs.readFileSync(path.join(__dirname, 'google-sheets-script.js'), 'utf8');
    res.setHeader('Content-Type', 'text/plain; charset=utf-8');
    res.send(code);
  } catch (err) {
    res.status(500).send('// Could not load google-sheets-script.js');
  }
});

app.get('/attend', (req, res) => {
  res.sendFile(path.join(PUBLIC_DIR, 'attend.html'));
});

app.get('/', (req, res) => {
  res.sendFile(path.join(PUBLIC_DIR, 'index.html'));
});

// Info & Settings
app.get('/api/info', async (req, res) => {
  const settings = await getSettings();
  const ips = getLocalIPv4Addresses();
  const { baseUrl, mode } = getBestScanBaseUrl(settings, req);
  const scanUrl = `${baseUrl}/attend`;

  res.json({
    port: PORT,
    lanIp: ips[0]?.address || baseUrl.replace(/^https?:\/\//, ''),
    allIps: ips,
    baseUrl,
    scanUrl,
    mode,
    storageMode: getStorageMode(settings),
    isVercel: IS_VERCEL,
    settings
  });
});

app.post('/api/settings', async (req, res) => {
  const current = await getSettings();
  const body = req.body || {};

  const next = { ...current };
  if (typeof body.eventName === 'string') {
    next.eventName = body.eventName.trim().slice(0, 80) || 'Attendance Sheet';
  }
  if (typeof body.customUrl === 'string') {
    const trimmed = body.customUrl.trim();
    if (trimmed && !isSafeHttpUrl(trimmed)) {
      return res.status(400).json({ error: 'Invalid URL. Please start with http:// or https://' });
    }
    next.customUrl = trimmed.replace(/\/+$/, '');
  }
  if (typeof body.googleSheetUrl === 'string') {
    const trimmed = body.googleSheetUrl.trim();
    if (trimmed && !isSafeHttpUrl(trimmed)) {
      return res.status(400).json({ error: 'Invalid Google Apps Script URL. Please start with https://' });
    }
    next.googleSheetUrl = trimmed;
  }
  if (typeof body.allowDuplicates === 'boolean') {
    next.allowDuplicates = body.allowDuplicates;
  }
  if (Array.isArray(body.domains)) {
    const cleaned = body.domains
      .map(d => String(d || '').trim().slice(0, 60))
      .filter(Boolean);
    if (cleaned.length > 0) {
      next.domains = [...new Set(cleaned)].slice(0, 40);
    }
  }

  await saveSettings(next);
  const { baseUrl, mode } = getBestScanBaseUrl(next, req);
  res.json({
    ok: true,
    settings: next,
    baseUrl,
    scanUrl: `${baseUrl}/attend`,
    mode,
    storageMode: getStorageMode(next)
  });
});

// QR Code endpoints (PNG & SVG)
app.get('/api/qr', async (req, res) => {
  try {
    const settings = await getSettings();
    const { baseUrl } = getBestScanBaseUrl(settings, req);
    const targetUrl = typeof req.query.url === 'string' && isSafeHttpUrl(req.query.url)
      ? req.query.url
      : `${baseUrl}/attend`;
    const size = Math.min(Math.max(Number(req.query.size) || 400, 160), 1200);

    const png = await QRCode.toBuffer(targetUrl, {
      type: 'png',
      width: size,
      margin: 3,
      errorCorrectionLevel: 'M',
      color: { dark: '#0f172a', light: '#ffffff' }
    });
    res.setHeader('Content-Type', 'image/png');
    res.setHeader('Cache-Control', 'no-store');
    res.send(png);
  } catch (err) {
    res.status(500).json({ error: 'Failed to generate QR code: ' + err.message });
  }
});

app.get('/api/qr.svg', async (req, res) => {
  try {
    const settings = await getSettings();
    const { baseUrl } = getBestScanBaseUrl(settings, req);
    const targetUrl = typeof req.query.url === 'string' && isSafeHttpUrl(req.query.url)
      ? req.query.url
      : `${baseUrl}/attend`;

    const svg = await QRCode.toString(targetUrl, {
      type: 'svg',
      margin: 3,
      errorCorrectionLevel: 'M',
      color: { dark: '#0f172a', light: '#ffffff' }
    });
    res.setHeader('Content-Type', 'image/svg+xml');
    res.setHeader('Cache-Control', 'no-store');
    res.send(svg);
  } catch (err) {
    res.status(500).json({ error: 'Failed to generate SVG QR code: ' + err.message });
  }
});

// Attendance CRUD
app.get('/api/attendance', async (req, res) => {
  const settings = await getSettings();
  const allRecords = await getRecords(settings);
  const stats = computeStats(allRecords);

  const search = String(req.query.search || '').trim().toLowerCase();
  const domainFilter = String(req.query.domain || '').trim().toLowerCase();
  const dateFilter = String(req.query.date || '').trim();

  let filtered = allRecords;
  if (search) {
    filtered = filtered.filter(r =>
      (r.name || '').toLowerCase().includes(search) ||
      (r.domain || '').toLowerCase().includes(search)
    );
  }
  if (domainFilter && domainFilter !== 'all') {
    filtered = filtered.filter(r => (r.domain || '').toLowerCase() === domainFilter);
  }
  if (dateFilter) {
    filtered = filtered.filter(r => r.date === dateFilter);
  }

  res.json({
    records: filtered,
    stats,
    storageMode: getStorageMode(settings),
    updatedAt: new Date().toISOString()
  });
});

app.post('/api/attendance', async (req, res) => {
  const body = req.body || {};
  const name = String(body.name || '').replace(/\s+/g, ' ').trim();
  const domain = String(body.domain || '').replace(/\s+/g, ' ').trim();
  const source = body.source === 'Manual' ? 'Manual' : 'QR Scan';
  const status = ['Present', 'Late', 'Excused'].includes(body.status) ? body.status : 'Present';

  if (!name || name.length < 2) {
    return res.status(400).json({ error: 'Kripya apna poora naam likhein (kam se kam 2 akshar).' });
  }
  if (name.length > 100) {
    return res.status(400).json({ error: 'Naam bahut lamba hai (max 100 characters).' });
  }
  if (!domain || domain.length < 2) {
    return res.status(400).json({ error: 'Kripya apna domain select karein ya likhein.' });
  }
  if (domain.length > 80) {
    return res.status(400).json({ error: 'Domain naam bahut lamba hai (max 80 characters).' });
  }

  const settings = await getSettings();
  const sheetUrl = getActiveGoogleSheetUrl(settings);
  const records = await getRecords(settings);
  const { date, time, isoTime } = getDateParts();

  if (!settings.allowDuplicates && source === 'QR Scan') {
    const duplicate = records.find(
      r =>
        r.date === date &&
        r.name.toLowerCase() === name.toLowerCase() &&
        r.domain.toLowerCase() === domain.toLowerCase()
    );
    if (duplicate) {
      return res.status(409).json({
        error: `Aapki attendance aaj (${date}) pehle hi lag chuki hai!`,
        alreadyMarked: true,
        record: duplicate
      });
    }
  }

  const record = {
    id: crypto.randomUUID(),
    name,
    domain,
    date,
    time,
    status,
    source,
    isoTime
  };

  let sheetSync = { sent: false };
  if (sheetUrl) {
    sheetSync = await sheetPostAction(sheetUrl, {
      action: 'add',
      eventName: settings.eventName,
      ...record
    });
    if (!sheetSync.sent && !redisClient && !blobSdk && IS_VERCEL) {
      return res.status(502).json({
        error: 'Google Sheet mein save nahi ho paya. Kripya Web App URL aur permission (Anyone) check karein.'
      });
    }
  }

  // Persist atomically in Vercel Blob, Redis, or local file
  if (redisClient) {
    records.push(record);
    await saveRecords(records);
  } else if (blobSdk) {
    await blobWriteJson(`${BLOB_RECORDS_PREFIX}${record.id}.json`, record);
  } else if (!sheetUrl) {
    records.push(record);
    await saveRecords(records);
  }

  res.status(201).json({
    ok: true,
    record,
    srNo: sheetSync?.data?.srNo || (records.length + 1),
    sheetSync
  });
});

app.put('/api/attendance/:id', async (req, res) => {
  const { id } = req.params;
  const settings = await getSettings();
  const sheetUrl = getActiveGoogleSheetUrl(settings);
  const records = await getRecords(settings);
  const idx = records.findIndex(r => r.id === id);
  if (idx === -1) {
    return res.status(404).json({ error: 'Record not found.' });
  }

  const body = req.body || {};
  if (typeof body.name === 'string') {
    const n = body.name.replace(/\s+/g, ' ').trim();
    if (n.length >= 2 && n.length <= 100) records[idx].name = n;
  }
  if (typeof body.domain === 'string') {
    const d = body.domain.replace(/\s+/g, ' ').trim();
    if (d.length >= 2 && d.length <= 80) records[idx].domain = d;
  }
  if (['Present', 'Late', 'Excused'].includes(body.status)) {
    records[idx].status = body.status;
  }

  if (sheetUrl) {
    await sheetPostAction(sheetUrl, {
      action: 'update',
      id,
      name: records[idx].name,
      domain: records[idx].domain,
      status: records[idx].status
    });
  }
  if (redisClient) {
    await saveRecords(records);
  } else if (blobSdk) {
    await blobWriteJson(`${BLOB_RECORDS_PREFIX}${id}.json`, records[idx]);
  } else if (!sheetUrl) {
    await saveRecords(records);
  }
  res.json({ ok: true, record: records[idx] });
});

app.delete('/api/attendance/:id', async (req, res) => {
  const { id } = req.params;
  const settings = await getSettings();
  const sheetUrl = getActiveGoogleSheetUrl(settings);
  if (sheetUrl) {
    const sheetRes = await sheetPostAction(sheetUrl, { action: 'delete', id });
    if (!sheetRes.sent && !redisClient && !blobSdk) {
      return res.status(502).json({ error: 'Could not delete row from Google Sheet.' });
    }
  }
  if (blobSdk) {
    await blobSdk.del(`${BLOB_RECORDS_PREFIX}${id}.json`);
    return res.json({ ok: true, deletedId: id });
  }
  const records = await getRecords(settings);
  if (redisClient || !sheetUrl) {
    const next = records.filter(r => r.id !== id);
    if (next.length === records.length && !sheetUrl) {
      return res.status(404).json({ error: 'Record not found.' });
    }
    await saveRecords(next);
    return res.json({ ok: true, remaining: next.length });
  }
  res.json({ ok: true, remaining: records.length });
});

app.delete('/api/attendance', async (req, res) => {
  const confirmHeader = req.get('X-Confirm-Clear');
  if (confirmHeader !== 'yes' && req.body?.confirm !== true) {
    return res.status(400).json({ error: 'Confirmation required to clear attendance sheet.' });
  }
  const settings = await getSettings();
  const sheetUrl = getActiveGoogleSheetUrl(settings);
  if (sheetUrl) {
    await sheetPostAction(sheetUrl, { action: 'clear' });
  }
  if (blobSdk) {
    const pathnames = await blobListAllRecordPathnames();
    if (pathnames.length > 0) {
      await blobSdk.del(pathnames);
    }
    return res.json({ ok: true, remaining: 0 });
  }
  if (redisClient || !sheetUrl) {
    await saveRecords([]);
  }
  res.json({ ok: true, remaining: 0 });
});

// Excel (.xlsx) & CSV export
app.get('/api/export/xlsx', async (req, res) => {
  const records = await getRecords();
  const stats = computeStats(records);
  const { date } = getDateParts();

  const sheetRows = records.map((rec, idx) => ({
    'Sr. No.': idx + 1,
    'Name': sanitizeSpreadsheetCell(rec.name),
    'Domain': sanitizeSpreadsheetCell(rec.domain),
    'Date': rec.date,
    'Time': rec.time,
    'Status': rec.status || 'Present',
    'Source': rec.source || 'QR Scan'
  }));

  const workbook = XLSX.utils.book_new();
  const attendanceSheet = sheetRows.length
    ? XLSX.utils.json_to_sheet(sheetRows)
    : XLSX.utils.aoa_to_sheet([['Sr. No.', 'Name', 'Domain', 'Date', 'Time', 'Status', 'Source']]);

  attendanceSheet['!cols'] = [
    { wch: 9 },
    { wch: 28 },
    { wch: 24 },
    { wch: 13 },
    { wch: 14 },
    { wch: 12 },
    { wch: 12 }
  ];

  const lastRow = Math.max(sheetRows.length + 1, 1);
  attendanceSheet['!autofilter'] = { ref: `A1:G${lastRow}` };
  XLSX.utils.book_append_sheet(workbook, attendanceSheet, 'Attendance List');

  const summaryRows = stats.domainBreakdown.map((item, idx) => ({
    'Sr. No.': idx + 1,
    'Domain': sanitizeSpreadsheetCell(item.domain),
    'Total Attendees': item.count
  }));
  const summarySheet = summaryRows.length
    ? XLSX.utils.json_to_sheet(summaryRows)
    : XLSX.utils.aoa_to_sheet([['Sr. No.', 'Domain', 'Total Attendees']]);
  summarySheet['!cols'] = [{ wch: 9 }, { wch: 28 }, { wch: 16 }];
  XLSX.utils.book_append_sheet(workbook, summarySheet, 'Domain Summary');

  const buffer = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });
  const filename = `Attendance_${date}.xlsx`;
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
  res.send(buffer);
});

app.get('/api/export/csv', async (req, res) => {
  const records = await getRecords();
  const csv = buildCsvString(records);
  const { date } = getDateParts();
  res.setHeader('Content-Type', 'text/csv; charset=utf-8');
  res.setHeader('Content-Disposition', `attachment; filename="Attendance_${date}.csv"`);
  res.send(csv);
});

if (require.main === module) {
  ensureLocalStorage();
  app.listen(PORT, '0.0.0.0', async () => {
    const settings = await getSettings();
    const { baseUrl } = getBestScanBaseUrl(settings);
    console.log('');
    console.log('====================================================');
    console.log('  QR Attendance Scanner Started Successfully!');
    console.log('====================================================');
    console.log(`  Admin Excel Sheet : http://localhost:${PORT}`);
    console.log(`  QR Scan Form URL  : ${baseUrl}/attend`);
    console.log(`  Storage Mode      : ${getStorageMode()}`);
    console.log('====================================================');
    console.log('');
  });
}

module.exports = app;
