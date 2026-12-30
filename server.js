'use strict';
const http = require('http');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { buildWorkbook } = require('./excel');
const webpush = require('web-push');

// Manager Web Push (VAPID). No manual env setup needed: on first boot the
// server generates a key pair and stores it in the settings table, then
// reuses it on every restart. If VAPID_PRIVATE_KEY is set in the env it is
// used as-is (public key derived from it) and nothing is stored.
// The private key never appears in code; the public key is served to the
// admin UI via /api/admin/push/status.
let vapidKeys = null; // { publicKey, privateKey }
let vapidReady = null;
function deriveVapidPublicKey(privateKeyB64Url) {
  const ecdh = crypto.createECDH('prime256v1');
  ecdh.setPrivateKey(Buffer.from(privateKeyB64Url, 'base64url'));
  return ecdh.getPublicKey(null, 'uncompressed').toString('base64url');
}
async function ensureVapidKeys() {
  if (vapidKeys) return vapidKeys;
  if (!vapidReady) {
    vapidReady = (async () => {
      let keys = null;
      if (process.env.VAPID_PRIVATE_KEY) {
        keys = { publicKey: deriveVapidPublicKey(process.env.VAPID_PRIVATE_KEY), privateKey: process.env.VAPID_PRIVATE_KEY };
      } else if (!pool) {
        const db = loadJson();
        if (!db.vapidKeys || !db.vapidKeys.publicKey || !db.vapidKeys.privateKey) {
          db.vapidKeys = webpush.generateVAPIDKeys();
          saveJson();
        }
        keys = db.vapidKeys;
      } else {
        const r = await pool.query("SELECT value FROM settings WHERE key='vapid'");
        if (r.rows[0] && r.rows[0].value && r.rows[0].value.publicKey && r.rows[0].value.privateKey) {
          keys = r.rows[0].value;
        } else {
          const generated = webpush.generateVAPIDKeys();
          await pool.query("INSERT INTO settings(key,value) VALUES('vapid',$1) ON CONFLICT(key) DO NOTHING",
            [JSON.stringify(generated)]);
          const r2 = await pool.query("SELECT value FROM settings WHERE key='vapid'");
          keys = r2.rows[0].value;
        }
      }
      webpush.setVapidDetails('https://up-attendance.onrender.com/', keys.publicKey, keys.privateKey);
      vapidKeys = keys;
      return keys;
    })().catch(e => { vapidReady = null; throw e; });
  }
  return vapidReady;
}

const PORT = process.env.PORT || 3000;
const ADMIN_PASSWORD = process.env.ADMIN_PASSWORD || '';
const DATA_FILE = process.env.DATA_FILE || path.join(__dirname, 'data.json');
const PUBLIC_DIR = path.join(__dirname, 'public');
const SHIFTS = {
  morning: { label: 'شفت الصباح', start: '05:00', end: '14:00', hours: 9 },
  evening: { label: 'شفت المساء', start: '13:00', end: '22:00', hours: 9 },
  night: { label: 'شفت الليل', start: '21:00', end: '06:00', hours: 9 },
  manager: { label: 'شفت المدير', start: '14:00', end: '21:00', hours: 7 },
};
const GRACE_MINUTES = 15;
// Editable shift times (admin panel); defaults above, overrides saved in settings.shifts.
const DEFAULT_SHIFT_TIMES = {
  morning: { start: '05:00', end: '14:00' },
  evening: { start: '13:00', end: '22:00' },
  night: { start: '21:00', end: '06:00' },
  managerTue: { start: '14:00', end: '21:00' },
  managerWed: { start: '22:00', end: '06:00' },
};
let shiftOverrides = {};
const DEFAULT_SHIFT_NAMES = { morning: 'شفت الصباح', evening: 'شفت المساء', night: 'شفت الليل', manager: 'شفت المدير' };
let shiftNames = { ...DEFAULT_SHIFT_NAMES };
let shiftHolidays = []; // [{shift:'evening', day:5}] weekly, Riyadh weekday 0=Sun..6=Sat
function riyadhDateStr(at) { const r = new Date(new Date(at).getTime() + 3 * 3600e3); return r.toISOString().slice(0, 10); }
function isShiftHoliday(shiftKey, at) { const day = new Date(new Date(at).getTime() + 3 * 3600e3).getUTCDay(); return shiftHolidays.some(h => h.shift === shiftKey && h.day === day); }
const NEXT_SHIFT = { morning: 'evening', evening: 'night', night: 'morning', manager: 'night' };
function hmToMin(hm) { const [h, m] = String(hm).split(':').map(Number); return h * 60 + m; }
function minToHm(min) { min = ((min % 1440) + 1440) % 1440; return String(Math.floor(min / 60)).padStart(2, '0') + ':' + String(min % 60).padStart(2, '0'); }
function withHours(t) { let d = hmToMin(t.end) - hmToMin(t.start); if (d <= 0) d += 1440; return { start: t.start, end: t.end, hours: d / 60 }; }
function shiftTimes(shiftKey, at) {
  const riyadh = new Date(new Date(at).getTime() + 3 * 3600e3);
  const day = riyadh.getUTCDay();
  const times = { ...DEFAULT_SHIFT_TIMES, ...shiftOverrides };
  if (shiftKey === 'manager') return withHours(day === 3 ? times.managerWed : times.managerTue);
  // Friday: morning off; evening starts/ends 10 minutes earlier than usual.
  if (day === 5 && shiftKey === 'evening') {
    const e = times.evening;
    return withHours({ start: minToHm(hmToMin(e.start) - 10), end: minToHm(hmToMin(e.end) - 10) });
  }
  return withHours(times[shiftKey] || DEFAULT_SHIFT_TIMES[shiftKey]);
}
function isFridayMorningOff(shiftKey, at = new Date()) {
  const riyadh = new Date(new Date(at).getTime() + 3 * 3600e3);
  return shiftKey === 'morning' && riyadh.getUTCDay() === 5;
}
const DEFAULT_SETTINGS = {
  shopLat: 21.402602, shopLng: 39.792198, radiusMeters: 30,
};

// ---------- storage: Postgres if DATABASE_URL, else local JSON file ----------
let pool = null;
if (process.env.DATABASE_URL) {
  const { Pool } = require('pg');
  pool = new Pool({ connectionString: process.env.DATABASE_URL, ssl: process.env.DATABASE_URL.includes('localhost') ? false : { rejectUnauthorized: false } });
}
let jsonDb = null;
function loadJson() {
  if (!jsonDb) {
    try { jsonDb = JSON.parse(fs.readFileSync(DATA_FILE, 'utf8')); }
    catch { jsonDb = { employees: [], checkins: [], requests: [], settings: { ...DEFAULT_SETTINGS }, seq: 1 }; }
  }
  return jsonDb;
}
function saveJson() { fs.writeFileSync(DATA_FILE, JSON.stringify(jsonDb, null, 2)); }

async function initDb() {
  if (!pool) { loadJson(); return; }
  await pool.query(`CREATE TABLE IF NOT EXISTS employees(
    id SERIAL PRIMARY KEY, name TEXT NOT NULL, mobile TEXT UNIQUE NOT NULL,
    device_token_hash TEXT, created_at TIMESTAMPTZ DEFAULT now())`);
  await pool.query(`CREATE TABLE IF NOT EXISTS checkins(
    id SERIAL PRIMARY KEY, employee_id INT REFERENCES employees(id),
    shift TEXT NOT NULL, checked_at TIMESTAMPTZ DEFAULT now(),
    lat DOUBLE PRECISION, lng DOUBLE PRECISION, distance_m DOUBLE PRECISION,
    late_minutes INT DEFAULT 0, photo_data TEXT, is_test BOOLEAN DEFAULT false)`);
  await pool.query(`CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value JSONB)`);
  await pool.query(`CREATE TABLE IF NOT EXISTS employee_requests(
    id SERIAL PRIMARY KEY, employee_id INT REFERENCES employees(id),
    type TEXT NOT NULL, subtype TEXT, days INT, req_date DATE, req_time TEXT,
    note TEXT, status TEXT NOT NULL DEFAULT 'pending',
    created_at TIMESTAMPTZ DEFAULT now(), decided_at TIMESTAMPTZ)`);
  await pool.query(`CREATE TABLE IF NOT EXISTS push_subscriptions(
    endpoint TEXT PRIMARY KEY, subscription JSONB NOT NULL,
    created_at TIMESTAMPTZ DEFAULT now())`);
  await pool.query(`ALTER TABLE checkins ADD COLUMN IF NOT EXISTS checked_out_at TIMESTAMPTZ`);
  await pool.query(`ALTER TABLE checkins ADD COLUMN IF NOT EXISTS checkout_photo TEXT`);
  // One-time fix 2026-12-22: Mohamed's Tuesday check-in was recorded as evening (13:00)
  // before the manager shift (14:00-22:00) existed, showing 56 false late minutes.
  await pool.query(`UPDATE checkins c SET shift='manager', late_minutes=0
    FROM employees e WHERE e.id=c.employee_id AND split_part(e.name,' ',1)='محمد'
    AND c.shift='evening' AND c.checked_at >= '2026-12-22T11:00:00Z'
    AND c.checked_at < '2026-12-22T12:00:00Z'`);
}
async function getSettings() {
  let s;
  if (!pool) s = { ...DEFAULT_SETTINGS, ...loadJson().settings };
  else {
    const r = await pool.query("SELECT value FROM settings WHERE key='main'");
    s = { ...DEFAULT_SETTINGS, ...(r.rows[0] ? r.rows[0].value : {}) };
  }
  if (s.shifts && typeof s.shifts === 'object') shiftOverrides = s.shifts;
  if (s.shiftNames && typeof s.shiftNames === 'object') shiftNames = { ...DEFAULT_SHIFT_NAMES, ...s.shiftNames };
  if (Array.isArray(s.shiftHolidays)) shiftHolidays = s.shiftHolidays;
  return s;
}
function testModeOn(s) { return !!(s.testUntil && Date.now() < new Date(s.testUntil).getTime()); }
async function setSettings(s) {
  if (!pool) { loadJson().settings = s; saveJson(); return; }
  await pool.query("INSERT INTO settings(key,value) VALUES('main',$1) ON CONFLICT(key) DO UPDATE SET value=$1", [JSON.stringify(s)]);
}
async function findEmployeeByMobile(mobile) {
  if (!pool) return loadJson().employees.find(e => e.mobile === mobile) || null;
  const r = await pool.query('SELECT * FROM employees WHERE mobile=$1', [mobile]);
  return r.rows[0] || null;
}
async function findEmployeeByTokenHash(hash) {
  if (!pool) return loadJson().employees.find(e => e.device_token_hash === hash) || null;
  const r = await pool.query('SELECT * FROM employees WHERE device_token_hash=$1', [hash]);
  return r.rows[0] || null;
}
async function createEmployee(name, mobile, hash) {
  if (!pool) {
    const db = loadJson();
    const e = { id: db.seq++, name, mobile, device_token_hash: hash, created_at: new Date().toISOString() };
    db.employees.push(e); saveJson(); return e;
  }
  const r = await pool.query('INSERT INTO employees(name,mobile,device_token_hash) VALUES($1,$2,$3) RETURNING *', [name, mobile, hash]);
  return r.rows[0];
}
async function listEmployees() {
  if (!pool) return loadJson().employees;
  return (await pool.query('SELECT id,name,mobile,device_token_hash,created_at FROM employees ORDER BY id')).rows;
}
async function unlinkEmployee(id) {
  if (!pool) { const e = loadJson().employees.find(x => x.id === id); if (e) { e.device_token_hash = null; saveJson(); } return !!e; }
  const r = await pool.query('UPDATE employees SET device_token_hash=NULL WHERE id=$1', [id]);
  return r.rowCount > 0;
}
const IMMEDIATE_LIMIT = 3;
function riyadhMonthKey(at = new Date()) { return riyadhDateStr(at).slice(0, 7); }
async function listRequests(employeeId = null) {
  if (!pool) {
    const db = loadJson(); if (!Array.isArray(db.requests)) db.requests = [];
    return db.requests
      .filter(r => employeeId === null || r.employee_id === employeeId)
      .map(r => ({ ...r, employee_name: (db.employees.find(e => e.id === r.employee_id) || {}).name || '' }))
      .sort((a, b) => new Date(b.created_at) - new Date(a.created_at));
  }
  const q = `SELECT r.*, e.name AS employee_name FROM employee_requests r
    JOIN employees e ON e.id=r.employee_id ${employeeId === null ? '' : 'WHERE r.employee_id=$1'}
    ORDER BY r.created_at DESC`;
  return (await pool.query(q, employeeId === null ? [] : [employeeId])).rows;
}
async function immediateUsedThisMonth(employeeId) {
  const rows = await listRequests(employeeId);
  const mk = riyadhMonthKey();
  return rows.filter(r => r.type === 'immediate' && r.status !== 'rejected' && riyadhMonthKey(r.created_at) === mk).length;
}
async function addRequest(empId, b) {
  const row = { employee_id: empId, type: b.type, subtype: b.subtype || null,
    days: b.days || null, req_date: b.date || null, req_time: b.time || null,
    note: b.note || null, status: 'pending' };
  if (!pool) {
    const db = loadJson(); if (!Array.isArray(db.requests)) db.requests = [];
    if (row.type === 'immediate' && await immediateUsedThisMonth(empId) >= IMMEDIATE_LIMIT) return null;
    const saved = { id: db.seq++, ...row, created_at: new Date().toISOString(), decided_at: null };
    db.requests.push(saved); saveJson(); return saved;
  }
  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    await client.query('SELECT pg_advisory_xact_lock($1)', [empId]);
    if (row.type === 'immediate') {
      const c = await client.query(`SELECT count(*)::int AS n FROM employee_requests
        WHERE employee_id=$1 AND type='immediate' AND status<>'rejected'
        AND to_char(created_at AT TIME ZONE 'Asia/Riyadh','YYYY-MM')=$2`, [empId, riyadhMonthKey()]);
      if (c.rows[0].n >= IMMEDIATE_LIMIT) { await client.query('ROLLBACK'); return null; }
    }
    const r = await client.query(`INSERT INTO employee_requests(employee_id,type,subtype,days,req_date,req_time,note)
      VALUES($1,$2,$3,$4,$5,$6,$7) RETURNING *`,
      [row.employee_id, row.type, row.subtype, row.days, row.req_date, row.req_time, row.note]);
    await client.query('COMMIT');
    return r.rows[0];
  } catch (e) { await client.query('ROLLBACK').catch(() => {}); throw e; }
  finally { client.release(); }
}
async function decideRequest(id, status) {
  if (!pool) {
    const db = loadJson(); if (!Array.isArray(db.requests)) db.requests = [];
    const r = db.requests.find(x => x.id === id);
    if (!r) return null;
    r.status = status; r.decided_at = new Date().toISOString(); saveJson(); return r;
  }
  const r = await pool.query('UPDATE employee_requests SET status=$1, decided_at=now() WHERE id=$2 RETURNING *', [status, id]);
  return r.rows[0] || null;
}
function validateRequest(b) {
  const types = ['leave', 'immediate', 'future'];
  if (!b || !types.includes(b.type)) return 'اختر نوع الطلب';
  const note = String(b.note || '').trim().slice(0, 300);
  const validDate = d => /^\d{4}-\d{2}-\d{2}$/.test(d || '') && !isNaN(new Date(d + 'T00:00:00+03:00'));
  if (b.type === 'leave') {
    const days = Number(b.days);
    if (!Number.isInteger(days) || days < 1 || days > 60) return 'أدخل عدد أيام الإجازة (1 إلى 60)';
    if (!validDate(b.date)) return 'اختر تاريخ بداية الإجازة';
    if (b.date < riyadhDateStr(new Date())) return 'تاريخ الإجازة لازم يكون اليوم أو بعده';
    return { type: 'leave', days, date: b.date, note };
  }
  if (!['late_arrival', 'early_leave'].includes(b.subtype)) return 'اختر: وصول متأخر أو خروج مبكر';
  if (b.type === 'immediate') return { type: 'immediate', subtype: b.subtype, note };
  if (!validDate(b.date)) return 'اختر تاريخ الاستئذان';
  if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(b.time || '')) return 'اختر وقت الاستئذان';
  if (new Date(`${b.date}T${b.time}:00+03:00`).getTime() <= Date.now()) return 'الاستئذان المستقبلي لازم يكون بتاريخ ووقت جايين';
  return { type: 'future', subtype: b.subtype, date: b.date, time: b.time, note };
}
async function authEmployee(req) {
  const token = (req.headers.authorization || '').replace('Bearer ', '');
  return token ? await findEmployeeByTokenHash(sha256(token)) : null;
}
async function addCheckin(c) {
  if (!pool) {
    const db = loadJson();
    const row = { id: db.seq++, ...c, checked_at: new Date().toISOString() };
    db.checkins.push(row); saveJson(); return row;
  }
  const r = await pool.query(
    'INSERT INTO checkins(employee_id,shift,lat,lng,distance_m,late_minutes,photo_data,is_test) VALUES($1,$2,$3,$4,$5,$6,$7,$8) RETURNING *',
    [c.employee_id, c.shift, c.lat, c.lng, c.distance_m, c.late_minutes, c.photo_data, c.is_test]);
  return r.rows[0];
}
async function listCheckins() {
  await getSettings().catch(() => {});
  let rows;
  if (!pool) {
    const db = loadJson();
    rows = db.checkins.map(c => ({ ...c, employee_name: (db.employees.find(e => e.id === c.employee_id) || {}).name || '', mobile: (db.employees.find(e => e.id === c.employee_id) || {}).mobile || '' }));
  } else {
    rows = (await pool.query(`SELECT c.*, e.name AS employee_name, e.mobile FROM checkins c
      JOIN employees e ON e.id=c.employee_id ORDER BY c.checked_at`)).rows;
  }
  rows.sort((a, b) => new Date(a.checked_at) - new Date(b.checked_at));
  return rows.map((c, i) => {
    const next = rows.slice(i + 1).find(x => !!x.is_test === !!c.is_test && x.employee_id !== c.employee_id);
    const start = new Date(c.checked_at);
    const t = shiftTimes(c.shift, c.checked_at);
    const riyadh = new Date(start.getTime() + 3 * 3600e3);
    const [eh, em] = t.end.split(':').map(Number);
    let shiftEnd = new Date(Date.UTC(riyadh.getUTCFullYear(), riyadh.getUTCMonth(), riyadh.getUTCDate(), eh - 3, em));
    if (shiftEnd.getTime() <= start.getTime()) shiftEnd = new Date(shiftEnd.getTime() + 864e5);
    const out = c.checked_out_at ? new Date(c.checked_out_at) : null;
    const durationMinutes = out ? Math.max(0, Math.round((Math.min(out, shiftEnd) - start) / 60000)) : null;
    const checkoutOpensAt = new Date(shiftEnd.getTime() - 10 * 60000);
    // If the next shift is on holiday that day, no replacement is coming:
    // the employee may check out at his shift end without waiting for anyone.
    const nextShiftKey = c.shift === 'manager' && new Date(start.getTime() + 3 * 3600e3).getUTCDay() === 3 ? 'morning' : NEXT_SHIFT[c.shift];
    const nextHoliday = isShiftHoliday(nextShiftKey, shiftEnd);
    const nextArrived = !!next || nextHoliday;
    return { ...c, duration_minutes: durationMinutes, ended_at: out ? out.toISOString() : null,
      arrival_delta: arrivalDelta(c.shift, c.checked_at),
      next_arrived: nextArrived, next_holiday: nextHoliday, next_arrived_at: next ? new Date(next.checked_at).toISOString() : null,
      checkout_opens_at: checkoutOpensAt.toISOString(),
      can_checkout: nextArrived && Date.now() >= checkoutOpensAt.getTime() };
  });
}

// ---------- manager push subscriptions ----------
async function listPushSubscriptions() {
  if (!pool) { const db = loadJson(); return Array.isArray(db.pushSubscriptions) ? db.pushSubscriptions : []; }
  return (await pool.query('SELECT endpoint, subscription FROM push_subscriptions')).rows;
}
async function savePushSubscription(sub) {
  if (!pool) {
    const db = loadJson(); if (!Array.isArray(db.pushSubscriptions)) db.pushSubscriptions = [];
    db.pushSubscriptions = db.pushSubscriptions.filter(s => s.endpoint !== sub.endpoint);
    db.pushSubscriptions.push(sub); saveJson(); return;
  }
  await pool.query(`INSERT INTO push_subscriptions(endpoint,subscription) VALUES($1,$2)
    ON CONFLICT(endpoint) DO UPDATE SET subscription=$2`, [sub.endpoint, JSON.stringify(sub)]);
}
async function deletePushSubscription(endpoint) {
  if (!pool) {
    const db = loadJson(); if (!Array.isArray(db.pushSubscriptions)) db.pushSubscriptions = [];
    db.pushSubscriptions = db.pushSubscriptions.filter(s => s.endpoint !== endpoint); saveJson(); return;
  }
  await pool.query('DELETE FROM push_subscriptions WHERE endpoint=$1', [endpoint]);
}
// Fire-and-forget: a push failure must never break check-in/checkout/requests.
function notifyManager(message) {
  (async () => {
    await ensureVapidKeys();
    const subs = await listPushSubscriptions();
    const payload = JSON.stringify({ title: message, body: 'تحضير موظفي الرصيفة', url: '/' });
    await Promise.all(subs.map(async row => {
      const sub = row.subscription || row;
      try {
        await webpush.sendNotification(sub, payload, { TTL: 3600, urgency: 'high' });
      } catch (e) {
        if (e && (e.statusCode === 404 || e.statusCode === 410)) {
          await deletePushSubscription(sub.endpoint).catch(() => {});
        } else console.error('push send failed', e && e.statusCode, e && e.message);
      }
    }));
  })().catch(e => console.error('notifyManager failed', e && e.message));
}
function firstNameOf(name) { return String(name || '').trim().split(/\s+/)[0] || ''; }

// ---------- helpers ----------
const sha256 = s => crypto.createHash('sha256').update(s).digest('hex');
function haversine(lat1, lng1, lat2, lng2) {
  const R = 6371000, rad = d => d * Math.PI / 180;
  const dLat = rad(lat2 - lat1), dLng = rad(lng2 - lng1);
  const a = Math.sin(dLat / 2) ** 2 + Math.cos(rad(lat1)) * Math.cos(rad(lat2)) * Math.sin(dLng / 2) ** 2;
  return 2 * R * Math.asin(Math.sqrt(a));
}
// Saudi time = UTC+3 (no DST). Shift start candidates in Riyadh wall time.
function lateMinutes(shiftKey, now = new Date()) {
  const [h, m] = shiftTimes(shiftKey, now).start.split(':').map(Number);
  const riyadh = new Date(now.getTime() + 3 * 3600e3);
  let best = null;
  for (const dayOffset of [-1, 0, 1]) {
    const cand = Date.UTC(riyadh.getUTCFullYear(), riyadh.getUTCMonth(), riyadh.getUTCDate() + dayOffset, h, m) - 3 * 3600e3;
    if (cand <= now.getTime() + 2 * 3600e3 && (!best || cand > best)) best = cand;
  }
  const afterStart = Math.floor((now.getTime() - best) / 60000);
  return Math.max(0, afterStart - GRACE_MINUTES);
}
function currentShiftStart(shiftKey, now = new Date()) {
  const [h, m] = shiftTimes(shiftKey, now).start.split(':').map(Number);
  const riyadh = new Date(now.getTime() + 3 * 3600e3);
  let best = null;
  for (const dayOffset of [-1, 0, 1]) {
    const cand = Date.UTC(riyadh.getUTCFullYear(), riyadh.getUTCMonth(), riyadh.getUTCDate() + dayOffset, h, m) - 3 * 3600e3;
    if (cand <= now.getTime() + 2 * 3600e3 && (!best || cand > best)) best = cand;
  }
  return best;
}
function arrivalDelta(shiftKey, at) {
  const now = new Date(at);
  const [h, m] = shiftTimes(shiftKey, at).start.split(':').map(Number);
  const riyadh = new Date(now.getTime() + 3 * 3600e3);
  let best = null;
  for (const dayOffset of [-1, 0, 1]) {
    const cand = Date.UTC(riyadh.getUTCFullYear(), riyadh.getUTCMonth(), riyadh.getUTCDate() + dayOffset, h, m) - 3 * 3600e3;
    if (cand <= now.getTime() + 2 * 3600e3 && (!best || cand > best)) best = cand;
  }
  return Math.floor((now.getTime() - best) / 60000); // negative = early, positive = after start
}
function adminToken() {
  const exp = Date.now() + 12 * 3600e3;
  const sig = crypto.createHmac('sha256', ADMIN_PASSWORD).update(String(exp)).digest('hex');
  return `${exp}.${sig}`;
}
function isAdmin(req) {
  if (!ADMIN_PASSWORD) return false;
  const cookie = (req.headers.cookie || '').split(';').map(s => s.trim()).find(s => s.startsWith('admin='));
  if (!cookie) return false;
  const [exp, sig] = cookie.slice(6).split('.');
  if (!exp || Number(exp) < Date.now()) return false;
  const expect = crypto.createHmac('sha256', ADMIN_PASSWORD).update(exp).digest('hex');
  return sig && crypto.timingSafeEqual(Buffer.from(sig.padEnd(64, '0').slice(0, 64)), Buffer.from(expect));
}
function send(res, code, body, type = 'application/json; charset=utf-8', headers = {}) {
  res.writeHead(code, { 'Content-Type': type, ...headers });
  res.end(Buffer.isBuffer(body) || typeof body === 'string' ? body : JSON.stringify(body));
}
function readBody(req) {
  return new Promise((resolve, reject) => {
    let size = 0; const chunks = [];
    req.on('data', c => { size += c.length; if (size > 4 * 1024 * 1024) { reject(new Error('too large')); req.destroy(); } else chunks.push(c); });
    req.on('end', () => { try { resolve(chunks.length ? JSON.parse(Buffer.concat(chunks).toString()) : {}); } catch { reject(new Error('bad json')); } });
    req.on('error', reject);
  });
}
const normalizeMobile = m => String(m || '').replace(/[\s-]/g, '').replace(/^\+966/, '0').replace(/^966/, '0');

// ---------- private export endpoint (for the daily Drive update task) ----------
// Protected by a dedicated EXPORT_TOKEN env var, separate from the admin
// password. The token is accepted ONLY via the x-export-token header
// (never the query string, so it cannot leak into URLs/logs) and compared
// timing-safe over SHA-256 hashes of both sides.
function exportTokenStatus(req) {
  const expected = process.env.EXPORT_TOKEN || '';
  if (!expected) return 'not-configured';
  const provided = req.headers['x-export-token'];
  if (typeof provided !== 'string' || !provided) return 'unauthorized';
  const a = crypto.createHash('sha256').update(provided).digest();
  const b = crypto.createHash('sha256').update(expected).digest();
  return crypto.timingSafeEqual(a, b) ? 'ok' : 'unauthorized';
}

// ---------- manager notification events (polled by an external script) ----------
// Derived read-only from checkins/employee_requests; no extra table, so it
// also covers events recorded before this endpoint existed. Protected by the
// same EXPORT_TOKEN header as the export endpoint. The poller stores the
// returned `cursor` and passes it back as ?cursor=... to get only newer
// events, ordered oldest first. ?since=<ISO time> works as a bootstrap.
const EVENT_RANK = { checkin: 0, checkout: 1, request: 2 };
function eventMessage(type, firstName) {
  if (type === 'checkin') return `حضر الموظف ${firstName}`;
  if (type === 'checkout') return `خرج الموظف ${firstName}`;
  return `جاك طلب من الموظف ${firstName}`;
}
function shapeEvent(r) {
  const at = new Date(r.at).toISOString();
  const name = String(r.employee_name || '').trim();
  const firstName = name.split(/\s+/)[0] || name;
  const ev = {
    id: `${r.type}-${r.ref_id}`,
    type: r.type,
    employee_id: r.employee_id,
    employee_name: name,
    first_name: firstName,
    at,
    message: eventMessage(r.type, firstName),
    cursor: `${at}|${EVENT_RANK[r.type]}|${r.ref_id}`,
  };
  if (r.shift) ev.shift = r.shift;
  if (r.type === 'request') {
    ev.request_type = r.request_type || null;
    ev.request_subtype = r.request_subtype || null;
    ev.request_status = r.request_status || null;
  }
  return ev;
}
function parseEventCursor(raw, sinceRaw) {
  if (raw) {
    const m = /^(.+)\|([012])\|(\d+)$/.exec(String(raw));
    if (m && !isNaN(new Date(m[1]))) return { at: new Date(m[1]).toISOString(), rank: Number(m[2]), id: Number(m[3]) };
    return null;
  }
  if (sinceRaw) {
    const d = new Date(sinceRaw);
    if (!isNaN(d)) return { at: d.toISOString(), rank: 2, id: Number.MAX_SAFE_INTEGER };
    return null;
  }
  return { at: new Date(0).toISOString(), rank: -1, id: 0 };
}
async function listEvents(cursor, limit) {
  let rows;
  if (!pool) {
    const db = loadJson();
    const nameOf = id => (db.employees.find(e => e.id === id) || {}).name || '';
    rows = [];
    for (const c of db.checkins) {
      if (c.is_test) continue;
      rows.push({ type: 'checkin', ref_id: c.id, employee_id: c.employee_id, employee_name: nameOf(c.employee_id), at: c.checked_at, shift: c.shift });
      if (c.checked_out_at) rows.push({ type: 'checkout', ref_id: c.id, employee_id: c.employee_id, employee_name: nameOf(c.employee_id), at: c.checked_out_at, shift: c.shift });
    }
    for (const r of (Array.isArray(db.requests) ? db.requests : [])) {
      rows.push({ type: 'request', ref_id: r.id, employee_id: r.employee_id, employee_name: nameOf(r.employee_id), at: r.created_at, request_type: r.type, request_subtype: r.subtype, request_status: r.status });
    }
    rows = rows.filter(r => {
      const t = new Date(r.at).getTime(), ct = new Date(cursor.at).getTime();
      if (t !== ct) return t > ct;
      if (EVENT_RANK[r.type] !== cursor.rank) return EVENT_RANK[r.type] > cursor.rank;
      return r.ref_id > cursor.id;
    }).sort((a, b) => new Date(a.at) - new Date(b.at) || EVENT_RANK[a.type] - EVENT_RANK[b.type] || a.ref_id - b.ref_id)
      .slice(0, limit);
  } else {
    rows = (await pool.query(`
      SELECT * FROM (
        SELECT 'checkin' AS type, c.id AS ref_id, c.employee_id, e.name AS employee_name,
               c.checked_at AS at, c.shift, NULL AS request_type, NULL AS request_subtype, NULL AS request_status
          FROM checkins c JOIN employees e ON e.id=c.employee_id
         WHERE NOT COALESCE(c.is_test,false)
        UNION ALL
        SELECT 'checkout', c.id, c.employee_id, e.name, c.checked_out_at, c.shift, NULL, NULL, NULL
          FROM checkins c JOIN employees e ON e.id=c.employee_id
         WHERE NOT COALESCE(c.is_test,false) AND c.checked_out_at IS NOT NULL
        UNION ALL
        SELECT 'request', r.id, r.employee_id, e.name, r.created_at, NULL, r.type, r.subtype, r.status
          FROM employee_requests r JOIN employees e ON e.id=r.employee_id
      ) ev
      WHERE (ev.at, CASE ev.type WHEN 'checkin' THEN 0 WHEN 'checkout' THEN 1 ELSE 2 END, ev.ref_id)
            > ($1::timestamptz, $2::int, $3::bigint)
      ORDER BY ev.at, CASE ev.type WHEN 'checkin' THEN 0 WHEN 'checkout' THEN 1 ELSE 2 END, ev.ref_id
      LIMIT $4`, [cursor.at, cursor.rank, cursor.id, limit])).rows;
  }
  return rows.map(shapeEvent);
}

// Build the .xlsx attendance workbook for a Gregorian month (YYYY-MM) or all records.
async function buildAttendanceExport(opts) {
  const { month = '', date = '' } = typeof opts === 'string' ? { month: opts } : (opts || {});
  const riyadhDate = c => new Date(new Date(c.checked_at).getTime() + 3 * 3600e3).toISOString().slice(0, 10);
  let rows = (await listCheckins()).filter(c => !c.is_test);
  if (/^\d{4}-\d{2}-\d{2}$/.test(date)) rows = rows.filter(c => riyadhDate(c) === date);
  else if (/^\d{4}-\d{2}$/.test(month)) rows = rows.filter(c => riyadhDate(c).slice(0, 7) === month);
  const period = /^\d{4}-\d{2}-\d{2}$/.test(date) ? `يوم ${date} (ميلادي)`
    : /^\d{4}-\d{2}$/.test(month) ? `شهر ${month} (ميلادي)` : 'كل السجلات (ميلادي)';
  const dur = m => m == null ? 'جارٍ' : `${Math.floor(m / 60)} س ${m % 60} د`;
  const detail = {
    name: 'التحضير',
    title: 'تحضير الموظفين — UP | فرع الرصيفة',
    subtitle: `${period} — إجمالي التحضيرات: ${rows.length}`,
    headers: [
      { label: '#', width: 6 }, { label: 'الموظف', width: 24 }, { label: 'الجوال', width: 16 },
      { label: 'الشفت', width: 16 }, { label: 'التاريخ (ميلادي)', width: 16 },
      { label: 'وقت التحضير', width: 14 }, { label: 'التأخير (دقيقة)', width: 15 },
      { label: 'الحالة', width: 14 }, { label: 'انتهى عند قدوم التالي (ميلادي)', width: 22 },
      { label: 'مدة الدوام', width: 14 }, { label: 'المسافة عن المحل (متر)', width: 19 },
      { label: 'صورة التحضير', width: 14 },
    ],
    rows: rows.map((c, i) => [
      { v: i + 1, kind: 'num' },
      { v: c.employee_name, kind: 'text' },
      { v: c.mobile, kind: 'center' },
      { v: shiftNames[c.shift] || SHIFTS[c.shift].label, kind: 'center' },
      { v: c.checked_at, kind: 'date' },
      { v: c.checked_at, kind: 'time' },
      { v: c.late_minutes || 0, kind: c.late_minutes > 0 ? 'late' : 'num' },
      { v: c.late_minutes > 0 ? 'متأخر' : 'في الوقت', kind: c.late_minutes > 0 ? 'late' : 'ok' },
      { v: c.ended_at || 'جارٍ', kind: c.ended_at ? 'datetime' : 'center' },
      { v: dur(c.duration_minutes), kind: 'center' },
      { v: c.distance_m, kind: 'num' },
      { v: c.photo_data ? 'موجودة' : 'لا توجد', kind: 'center' },
    ]),
  };
  const byEmp = new Map();
  for (const c of rows) {
    const k = c.mobile || c.employee_name;
    if (!byEmp.has(k)) byEmp.set(k, { name: c.employee_name, mobile: c.mobile, count: 0, lateCount: 0, lateTotal: 0, durationTotal: 0 });
    const s = byEmp.get(k);
    s.count++; if (c.late_minutes > 0) s.lateCount++;
    s.lateTotal += c.late_minutes || 0; s.durationTotal += c.duration_minutes || 0;
  }
  const summary = {
    name: 'ملخص الموظفين',
    title: 'ملخص الموظفين — UP | فرع الرصيفة',
    subtitle: period,
    headers: [
      { label: '#', width: 6 }, { label: 'الموظف', width: 24 }, { label: 'الجوال', width: 16 },
      { label: 'عدد التحضيرات', width: 16 }, { label: 'مرات التأخير', width: 15 },
      { label: 'مجموع دقائق التأخير', width: 20 }, { label: 'متوسط التأخير (دقيقة)', width: 20 },
      { label: 'مجموع مدة الدوام', width: 18 },
    ],
    rows: [...byEmp.values()].sort((a, b) => a.name.localeCompare(b.name, 'ar')).map((s, i) => [
      { v: i + 1, kind: 'num' },
      { v: s.name, kind: 'text' },
      { v: s.mobile, kind: 'center' },
      { v: s.count, kind: 'num' },
      { v: s.lateCount, kind: s.lateCount > 0 ? 'late' : 'num' },
      { v: s.lateTotal, kind: s.lateTotal > 0 ? 'late' : 'num' },
      { v: s.count ? Math.round((s.lateTotal / s.count) * 10) / 10 : 0, kind: 'num' },
      { v: dur(s.durationTotal), kind: 'center' },
    ]),
  };
  return {
    buf: buildWorkbook([detail, summary]),
    filename: `attendance-${/^\d{4}-\d{2}-\d{2}$/.test(date) ? date : /^\d{4}-\d{2}$/.test(month) ? month : 'all'}.xlsx`,
    period, count: rows.length,
  };
}

async function handler(req, res) {
  const url = new URL(req.url, 'http://x');
  const p = url.pathname;
  try {
    if (p === '/api/time' && req.method === 'GET') return send(res, 200, { serverTime: Date.now() });
    if (p === '/api/config' && req.method === 'GET') {
      const s = await getSettings();
      await getSettings().catch(() => {}); return send(res, 200, { serverTime: Date.now(), shifts: SHIFTS, shiftNames, graceMinutes: GRACE_MINUTES, radiusMeters: s.radiusMeters, shopLat: s.shopLat, shopLng: s.shopLng, theme: s.theme || null, adminConfigured: !!ADMIN_PASSWORD });
    }

    if (p === '/api/register' && req.method === 'POST') {
      const { name, mobile } = await readBody(req);
      const mob = normalizeMobile(mobile);
      if (!name || !/^05\d{8}$/.test(mob)) return send(res, 400, { error: 'أدخل الاسم ورقم جوال صحيح يبدأ بـ 05' });
      const existing = await findEmployeeByMobile(mob);
      const token = crypto.randomBytes(32).toString('hex');
      let emp;
      if (existing) { // same employee: rebind to this browser/app
        if (!pool) { existing.device_token_hash = sha256(token); existing.name = name; saveJson(); emp = existing; }
        else emp = (await pool.query('UPDATE employees SET device_token_hash=$1,name=$2 WHERE id=$3 RETURNING *', [sha256(token), name, existing.id])).rows[0];
      } else emp = await createEmployee(String(name).trim(), mob, sha256(token));
      return send(res, 200, { token, employee: { id: emp.id, name: emp.name, mobile: emp.mobile } });
    }
    if (p === '/api/me' && req.method === 'GET') {
      const token = (req.headers.authorization || '').replace('Bearer ', '');
      const emp = token && await findEmployeeByTokenHash(sha256(token));
      if (!emp) return send(res, 401, { error: 'غير مسجل' });
      return send(res, 200, { employee: { id: emp.id, name: emp.name, mobile: emp.mobile } });
    }
    if (p === '/api/my-records' && req.method === 'GET') {
      const token = (req.headers.authorization || '').replace('Bearer ', '');
      const emp = token && await findEmployeeByTokenHash(sha256(token));
      if (!emp) return send(res, 401, { error: 'غير مسجل' });
      const rows = await listCheckins();
      const mine = rows.filter(r => r.employee_id === emp.id && !r.is_test).reverse();
      return send(res, 200, { records: mine.map(r => ({ id: r.id, shift: r.shift, checked_at: r.checked_at, ended_at: r.ended_at, checked_out_at: r.checked_out_at || null, next_arrived: r.next_arrived, can_checkout: r.can_checkout, checkout_opens_at: r.checkout_opens_at, late_minutes: r.late_minutes, arrival_delta: r.arrival_delta, duration_minutes: r.duration_minutes, photo_data: r.photo_data })) });
    }
    if (p === '/api/my-requests' && req.method === 'GET') {
      const emp = await authEmployee(req);
      if (!emp) return send(res, 401, { error: 'غير مسجل' });
      return send(res, 200, { requests: await listRequests(emp.id),
        immediateUsed: await immediateUsedThisMonth(emp.id), immediateLimit: IMMEDIATE_LIMIT });
    }
    if (p === '/api/my-requests' && req.method === 'POST') {
      const emp = await authEmployee(req);
      if (!emp) return send(res, 401, { error: 'سجّل أولًا من هذا الجهاز' });
      const v = validateRequest(await readBody(req));
      if (typeof v === 'string') return send(res, 400, { error: v });
      const saved = await addRequest(emp.id, v);
      if (!saved) return send(res, 403, { error: `وصلت حد الاستئذان الفوري هذا الشهر (${IMMEDIATE_LIMIT} من ${IMMEDIATE_LIMIT})، ما تقدر ترسل رابع في نفس الشهر` });
      notifyManager(`جاك طلب من الموظف ${firstNameOf(emp.name)}`);
      return send(res, 200, { ok: true, request: saved,
        immediateUsed: await immediateUsedThisMonth(emp.id), immediateLimit: IMMEDIATE_LIMIT });
    }
    if (p === '/api/checkin' && req.method === 'POST') {
      const token = (req.headers.authorization || '').replace('Bearer ', '');
      const emp = token && await findEmployeeByTokenHash(sha256(token));
      if (!emp) return send(res, 401, { error: 'سجّل أولًا من هذا الجهاز' });
      const { shift, lat, lng, photo } = await readBody(req);
      if (!SHIFTS[shift]) return send(res, 400, { error: 'اختر الشفت' });
      if (isFridayMorningOff(shift)) return send(res, 403, { error: 'شفت الصباح يوم الجمعة إجازة' });
      await getSettings().catch(() => {});
      if (isShiftHoliday(shift, new Date())) return send(res, 403, { error: 'هذا الشفت إجازة اليوم' });
      if (shift === 'manager') {
        const riyadhDay = new Date(Date.now() + 3 * 3600e3).getUTCDay();
        if (riyadhDay !== 2 && riyadhDay !== 3) return send(res, 403, { error: 'شفت المدير الثلاثاء 2–9 والأربعاء 10 الليل–6 الفجر فقط' });
        if (String(emp.name || '').trim().split(/\s+/)[0] !== 'محمد') return send(res, 403, { error: 'شفت المدير لمحمد فقط' });
      }
      if (typeof lat !== 'number' || typeof lng !== 'number') return send(res, 400, { error: 'الموقع مطلوب للتحضير' });
      if (!photo || !String(photo).startsWith('data:image/')) return send(res, 400, { error: 'صورة المحل مطلوبة للتحضير' });
      if (String(photo).length > 2.5 * 1024 * 1024) return send(res, 400, { error: 'الصورة كبيرة جدًا' });
      const s = await getSettings();
      const center = { lat: s.shopLat, lng: s.shopLng };
      const distance = Math.round(haversine(lat, lng, center.lat, center.lng));
      if (distance > s.radiusMeters) return send(res, 403, { error: `أنت خارج نطاق المحل (${distance} متر، المسموح ${s.radiusMeters} متر)`, distance });
      const shiftStart = currentShiftStart(shift);
      const existingRows = await listCheckins();
      const duplicate = existingRows.find(r => r.employee_id === emp.id && r.shift === shift && !r.is_test
        && new Date(r.checked_at).getTime() >= shiftStart - 2 * 3600e3);
      if (duplicate) return send(res, 409, { error: 'أنت محضّر دخولك لهذا الشفت أصلًا', checked_at: duplicate.checked_at });
      const late = lateMinutes(shift);
      const row = await addCheckin({ employee_id: emp.id, shift, lat, lng, distance_m: distance, late_minutes: late, photo_data: photo, is_test: false });
      if (shift !== 'manager') notifyManager(`حضر الموظف ${firstNameOf(emp.name)}`);
      return send(res, 200, { ok: true, checked_at: row.checked_at, late_minutes: late, distance, is_test: false });
    }
    if (p === '/api/checkout' && req.method === 'POST') {
      const token = (req.headers.authorization || '').replace('Bearer ', '');
      const emp = token && await findEmployeeByTokenHash(sha256(token));
      if (!emp) return send(res, 401, { error: 'سجّل أولًا من هذا الجهاز' });
      const { lat, lng, photo } = await readBody(req);
      if (typeof lat !== 'number' || typeof lng !== 'number') return send(res, 400, { error: 'الموقع مطلوب للخروج' });
      if (!photo || !String(photo).startsWith('data:image/')) return send(res, 400, { error: 'صورة المحل مطلوبة للخروج' });
      if (String(photo).length > 2.5 * 1024 * 1024) return send(res, 400, { error: 'الصورة كبيرة جدًا' });
      const s = await getSettings();
      const distance = Math.round(haversine(lat, lng, s.shopLat, s.shopLng));
      if (distance > s.radiusMeters) return send(res, 403, { error: `أنت خارج نطاق المحل (${distance} متر، المسموح ${s.radiusMeters} متر)`, distance });
      const rows = await listCheckins();
      const open = rows.filter(r => r.employee_id === emp.id && !r.is_test && !r.checked_out_at).pop();
      if (!open) return send(res, 400, { error: 'ما عندك تحضير دخول مفتوح' });
      if (!open.next_arrived) return send(res, 403, { error: 'ما تقدر تخرج إلا بوجود موظف ثاني حضّر دخوله' });
      if (Date.now() < new Date(open.checkout_opens_at).getTime()) return send(res, 403, { error: 'ما تقدر تخرج إلا قبل نهاية دوامك بـ10 دقائق' });
      const nowIso = new Date().toISOString();
      if (!pool) { const db = loadJson(); const c = db.checkins.find(x => x.id === open.id); c.checked_out_at = nowIso; c.checkout_photo = photo; saveJson(); }
      else await pool.query('UPDATE checkins SET checked_out_at=now(), checkout_photo=$1 WHERE id=$2', [photo, open.id]);
      if (open.shift !== 'manager') notifyManager(`خرج الموظف ${firstNameOf(emp.name)}`);
      return send(res, 200, { ok: true, checked_out_at: nowIso });
    }
    if (p === '/api/events' && req.method === 'GET') {
      const status = exportTokenStatus(req);
      if (status === 'not-configured') return send(res, 503, { error: 'الأحداث غير مهيأة' });
      if (status !== 'ok') return send(res, 401, { error: 'غير مصرّح' });
      const cursor = parseEventCursor(url.searchParams.get('cursor'), url.searchParams.get('since'));
      if (!cursor) return send(res, 400, { error: 'cursor أو since غير صحيح' });
      const limit = Math.min(500, Math.max(1, Number(url.searchParams.get('limit')) || 100));
      const events = await listEvents(cursor, limit);
      return send(res, 200, {
        ok: true,
        server_time: new Date().toISOString(),
        count: events.length,
        events,
        cursor: events.length ? events[events.length - 1].cursor
          : (url.searchParams.get('cursor') || `${cursor.at}|${cursor.rank}|${cursor.id}`),
      });
    }
    if (p === '/api/export.xlsx' && req.method === 'GET') {
      const status = exportTokenStatus(req);
      if (status === 'not-configured') return send(res, 503, { error: 'التصدير غير مهيأ' });
      if (status !== 'ok') return send(res, 401, { error: 'غير مصرّح' });
      const { buf, filename } = await buildAttendanceExport(url.searchParams.get('month') || '');
      return send(res, 200, buf, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        { 'Content-Disposition': `attachment; filename="${filename}"`, 'Content-Length': buf.length, 'Cache-Control': 'no-store' });
    }
    // ----- admin -----
    if (p === '/api/admin/login' && req.method === 'POST') {
      if (!ADMIN_PASSWORD) return send(res, 503, { error: 'كلمة سر المدير غير مضبوطة (ADMIN_PASSWORD)' });
      const { password } = await readBody(req);
      const ok = password && crypto.timingSafeEqual(Buffer.from(sha256(password)), Buffer.from(sha256(ADMIN_PASSWORD)));
      if (!ok) return send(res, 401, { error: 'كلمة السر غير صحيحة' });
      return send(res, 200, { ok: true }, 'application/json; charset=utf-8',
        { 'Set-Cookie': `admin=${adminToken()}; HttpOnly; Path=/; Max-Age=43200; SameSite=Lax${process.env.NODE_ENV === 'production' ? '; Secure' : ''}` });
    }
    if (p.startsWith('/api/admin/')) {
      if (p === '/api/admin/logout' && req.method === 'POST') {
      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8',
        'Set-Cookie': `admin=; HttpOnly; Path=/; Max-Age=0; SameSite=Lax${process.env.NODE_ENV === 'production' ? '; Secure' : ''}` });
      return res.end(JSON.stringify({ ok: true }));
    }
    if (p === '/api/admin/me' && req.method === 'GET') {
        return send(res, 200, { admin: isAdmin(req) });
      }
      if (p === '/api/admin/reopen' && req.method === 'POST' && exportTokenStatus(req)==='ok') {
        const { id } = await readBody(req);
        if (pool) await pool.query('UPDATE checkins SET checked_out_at=NULL, checkout_photo=NULL WHERE id=$1', [Number(id)]);
        return send(res, 200, { ok: true });
      }
      if (!isAdmin(req)) return send(res, 401, { error: 'دخول المدير فقط' });
      if (p === '/api/admin/records' && req.method === 'GET') {
        const rows = await listCheckins();
        return send(res, 200, { records: rows.reverse() });
      }
      if (p === '/api/admin/archive' && req.method === 'GET') {
        const st = await getSettings();
        return send(res, 200, { months: st.archivedMonths || [] });
      }
      if (p === '/api/admin/archive' && req.method === 'POST') {
        const { month } = await readBody(req);
        if (!/^\d{4}-\d{2}$/.test(month || '')) return send(res, 400, { error: 'اختر الشهر' });
        const st = await getSettings();
        st.archivedMonths = [...new Set([...(st.archivedMonths || []), month])].sort();
        await saveSettings(st);
        return send(res, 200, { ok: true, months: st.archivedMonths });
      }
      if (p === '/api/admin/checkout' && req.method === 'POST') {
        const { id } = await readBody(req);
        const rows = await listCheckins();
        const rec = rows.find(r => r.id === Number(id));
        if (!rec) return send(res, 404, { error: 'التحضير غير موجود' });
        if (rec.checked_out_at) return send(res, 400, { error: 'الموظف مسجل خروجه أصلًا' });
        const shiftEnd = new Date(currentShiftStart(rec.shift, new Date(rec.checked_at)) + shiftTimes(rec.shift, rec.checked_at).hours * 3600e3);
        if (Date.now() < shiftEnd.getTime()) return send(res, 403, { error: 'ما تقدر تسجل خروجه إلا بعد نهاية دوامه الرسمي' });
        if (!pool) { const db = loadJson(); const c = db.checkins.find(x => x.id === rec.id); c.checked_out_at = new Date().toISOString(); saveJson(); }
        else await pool.query('UPDATE checkins SET checked_out_at=now() WHERE id=$1', [rec.id]);
        if (rec.shift !== 'manager') notifyManager(`خرج الموظف ${firstNameOf(rec.employee_name)}`);
        return send(res, 200, { ok: true });
      }
      if (p === '/api/admin/reopen' && req.method === 'POST') {
        const { id } = await readBody(req);
        if (!pool) { const db = loadJson(); const c = db.checkins.find(x => x.id === Number(id)); if (c) { c.checked_out_at = null; c.checkout_photo = null; saveJson(); } }
        else await pool.query('UPDATE checkins SET checked_out_at=NULL, checkout_photo=NULL WHERE id=$1', [Number(id)]);
        return send(res, 200, { ok: true });
      }
      if (p === '/api/admin/manual-record' && req.method === 'POST') {
        const b = await readBody(req);
        const empId = Number(b.employee_id);
        if (!empId || !SHIFTS[b.shift]) return send(res, 400, { error: 'اختر الموظف والشفت' });
        const start = new Date(b.checked_at), end = b.checked_out_at ? new Date(b.checked_out_at) : null;
        if (isNaN(start)) return send(res, 400, { error: 'تاريخ ووقت الدخول غير صحيح' });
        if (end && (isNaN(end) || end <= start)) return send(res, 400, { error: 'وقت الخروج لازم يكون بعد الدخول' });
        const late = lateMinutes(b.shift, start);
        if (!pool) {
          const db = loadJson();
          const row = { id: db.seq++, employee_id: empId, shift: b.shift, checked_at: start.toISOString(),
            checked_out_at: end ? end.toISOString() : null, lat: null, lng: null, distance_m: null,
            late_minutes: late, photo_data: null, is_test: false };
          db.checkins.push(row); saveJson(); return send(res, 200, { ok: true, id: row.id });
        }
        const r = await pool.query(
          'INSERT INTO checkins(employee_id,shift,checked_at,checked_out_at,late_minutes,is_test) VALUES($1,$2,$3,$4,$5,false) RETURNING id',
          [empId, b.shift, start.toISOString(), end ? end.toISOString() : null, late]);
        return send(res, 200, { ok: true, id: r.rows[0].id });
      }
      if (p === '/api/admin/records' && req.method === 'DELETE') {
        let deleted = 0;
        if (!pool) { const db = loadJson(); deleted = db.checkins.length; db.checkins = []; saveJson(); }
        else { const r = await pool.query('DELETE FROM checkins'); deleted = r.rowCount; }
        return send(res, 200, { ok: true, deleted });
      }
      if (p === '/api/admin/record' && req.method === 'DELETE') {
        const id = Number(url.searchParams.get('id'));
        if (!pool) { const db = loadJson(); const n = db.checkins.length; db.checkins = db.checkins.filter(c => c.id !== id); saveJson(); return send(res, 200, { ok: true, deleted: n - db.checkins.length }); }
        const r = await pool.query('DELETE FROM checkins WHERE id=$1', [id]);
        return send(res, 200, { ok: true, deleted: r.rowCount });
      }
      if (p === '/api/admin/employee' && req.method === 'DELETE') {
        const id = Number(url.searchParams.get('id'));
        if (!pool) { const db = loadJson(); db.checkins = db.checkins.filter(c => c.employee_id !== id); if (Array.isArray(db.requests)) db.requests = db.requests.filter(r => r.employee_id !== id); const n = db.employees.length; db.employees = db.employees.filter(e => e.id !== id); saveJson(); return send(res, 200, { ok: true, deleted: n - db.employees.length }); }
        await pool.query('DELETE FROM employee_requests WHERE employee_id=$1', [id]);
        await pool.query('DELETE FROM checkins WHERE employee_id=$1', [id]);
        const r = await pool.query('DELETE FROM employees WHERE id=$1', [id]);
        return send(res, 200, { ok: true, deleted: r.rowCount });
      }
      if (p === '/api/admin/employees' && req.method === 'GET') {
        const emps = await listEmployees();
        return send(res, 200, { employees: emps.map(e => ({ id: e.id, name: e.name, mobile: e.mobile, linked: !!e.device_token_hash, created_at: e.created_at })) });
      }
      if (p === '/api/admin/requests' && req.method === 'GET') {
        return send(res, 200, { requests: await listRequests() });
      }
      if (p === '/api/admin/requests/decide' && req.method === 'POST') {
        const { id, status } = await readBody(req);
        if (!['approved', 'rejected'].includes(status)) return send(res, 400, { error: 'اختر موافقة أو رفض' });
        const saved = await decideRequest(Number(id), status);
        if (!saved) return send(res, 404, { error: 'الطلب غير موجود' });
        return send(res, 200, { ok: true, request: saved });
      }
      if (p === '/api/admin/push/status' && req.method === 'GET') {
        const keys = await ensureVapidKeys();
        const subs = await listPushSubscriptions();
        return send(res, 200, { configured: !!keys, publicKey: keys.publicKey, subscriptions: subs.length });
      }
      if (p === '/api/admin/push/subscribe' && req.method === 'POST') {
        const { subscription } = await readBody(req);
        if (!subscription || typeof subscription.endpoint !== 'string' || !subscription.keys
          || !subscription.keys.p256dh || !subscription.keys.auth)
          return send(res, 400, { error: 'اشتراك إشعارات غير صحيح' });
        await savePushSubscription(subscription);
        return send(res, 200, { ok: true, configured: !!(await ensureVapidKeys()) });
      }
      if (p === '/api/admin/push/unsubscribe' && req.method === 'POST') {
        const { endpoint } = await readBody(req);
        if (endpoint) await deletePushSubscription(String(endpoint));
        return send(res, 200, { ok: true });
      }
      if (p === '/api/admin/push/test' && req.method === 'POST') {
        await ensureVapidKeys();
        notifyManager('إشعارات المدير شغالة');
        return send(res, 200, { ok: true });
      }
      if (p === '/api/admin/unlink' && req.method === 'POST') {
        const { id } = await readBody(req);
        return send(res, 200, { ok: await unlinkEmployee(Number(id)) });
      }
      if (p === '/api/admin/shifts' && req.method === 'GET') {
        await getSettings();
        return send(res, 200, { shifts: { ...DEFAULT_SHIFT_TIMES, ...shiftOverrides }, shiftNames, shiftHolidays });
      }
      if (p === '/api/admin/shifts' && req.method === 'PUT') {
        const b = await readBody(req);
        const valid = v => typeof v === 'string' && /^([01]\d|2[0-3]):[0-5]\d$/.test(v);
        const next = {};
        for (const k of Object.keys(DEFAULT_SHIFT_TIMES)) {
          const v = b && b.shifts && b.shifts[k];
          if (!v || !valid(v.start) || !valid(v.end) || v.start === v.end)
            return send(res, 400, { error: 'أدخل وقت بداية ونهاية صحيحين لكل شفت' });
          next[k] = { start: v.start, end: v.end };
        }
        const s = await getSettings(); s.shifts = next; shiftOverrides = next;
        if (b.shiftNames && typeof b.shiftNames === 'object') {
          const names = { ...DEFAULT_SHIFT_NAMES };
          for (const k of Object.keys(DEFAULT_SHIFT_NAMES)) {
            const v = String(b.shiftNames[k] || '').trim().slice(0, 40);
            if (v) names[k] = v;
          }
          s.shiftNames = names; shiftNames = names;
        }
        await setSettings(s);
        return send(res, 200, { ok: true, shifts: next, shiftNames });
      }
      if (p === '/api/admin/shift-holidays' && req.method === 'POST') {
        const b = await readBody(req);
        if (!DEFAULT_SHIFT_NAMES[b.shift] || !Number.isInteger(b.day) || b.day < 0 || b.day > 6)
          return send(res, 400, { error: 'اختر الشفت ويوم الإجازة' });
        const s = await getSettings();
        const list = (Array.isArray(s.shiftHolidays) ? s.shiftHolidays : []).filter(h => Number.isInteger(h.day));
        if (!list.some(h => h.shift === b.shift && h.day === b.day)) list.push({ shift: b.shift, day: b.day });
        list.sort((a, b2) => a.day - b2.day);
        s.shiftHolidays = list; shiftHolidays = list;
        await setSettings(s);
        return send(res, 200, { ok: true, shiftHolidays: list });
      }
      if (p === '/api/admin/shift-holidays' && req.method === 'DELETE') {
        const b = await readBody(req);
        const s = await getSettings();
        const list = (Array.isArray(s.shiftHolidays) ? s.shiftHolidays : []).filter(h => !(h.shift === b.shift && h.day === b.day));
        s.shiftHolidays = list; shiftHolidays = list;
        await setSettings(s);
        return send(res, 200, { ok: true, shiftHolidays: list });
      }
      if (p === '/api/admin/settings' && req.method === 'GET') { const s = await getSettings(); return send(res, 200, { ...s, testMode: testModeOn(s) }); }
      if (p === '/api/admin/settings' && req.method === 'PUT') {
        const b = await readBody(req); const s = await getSettings();
        if (typeof b.shopLat === 'number') s.shopLat = b.shopLat;
        if (typeof b.shopLng === 'number') s.shopLng = b.shopLng;
        if (typeof b.radiusMeters === 'number' && b.radiusMeters >= 5 && b.radiusMeters <= 500) s.radiusMeters = b.radiusMeters;
        if (b.testMode === true) s.testUntil = new Date(Date.now() + 2 * 3600e3).toISOString();
        if (b.testMode === false) s.testUntil = null;
        if (b.theme && typeof b.theme === 'object') {
          const keys = ['header','logo','headerText','accent','paper','card','ink','muted','heading','line','btn','btnText','inputBg'];
          const theme = {};
          for (const k of keys) if (/^#[0-9a-fA-F]{6}$/.test(b.theme[k] || '')) theme[k] = b.theme[k].toLowerCase();
          if (Object.keys(theme).length) s.theme = theme;
        }
        await setSettings(s); return send(res, 200, { ...s, testMode: testModeOn(s) });
      }
      if (p === '/api/admin/export.xlsx' && req.method === 'GET') {
        const { buf, filename } = await buildAttendanceExport(url.searchParams.get('month') || '');
        return send(res, 200, buf, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          { 'Content-Disposition': `attachment; filename="${filename}"`, 'Content-Length': buf.length });
      }
    }
    // static
    const file = p === '/' ? 'index.html' : p.slice(1);
    const full = path.join(PUBLIC_DIR, file);
    if (!full.startsWith(PUBLIC_DIR) || !fs.existsSync(full) || fs.statSync(full).isDirectory()) return send(res, 404, { error: 'not found' });
    const types = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.jpg': 'image/jpeg', '.png': 'image/png', '.webmanifest': 'application/manifest+json' };
    return send(res, 200, fs.readFileSync(full), types[path.extname(full)] || 'application/octet-stream');
  } catch (e) {
    console.error(e);
    return send(res, 500, { error: 'حدث خطأ، حاول مرة أخرى' });
  }
}

initDb().then(async () => { await getSettings().catch(() => {});
  await ensureVapidKeys().catch(e => console.error('VAPID setup failed', e.message));
  http.createServer(handler).listen(PORT, () => console.log(`attendance-app on :${PORT} db=${pool ? 'postgres' : 'json-file'} admin=${ADMIN_PASSWORD ? 'set' : 'NOT SET'} export=${process.env.EXPORT_TOKEN ? 'set' : 'NOT SET'} push=${vapidKeys ? 'ready' : 'NOT READY'}`));
}).catch(e => { console.error('DB init failed', e); process.exit(1); });
