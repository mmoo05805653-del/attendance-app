'use strict';
const http = require('http');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const PORT = process.env.PORT || 3000;
const ADMIN_PASSWORD = process.env.ADMIN_PASSWORD || '';
const DATA_FILE = process.env.DATA_FILE || path.join(__dirname, 'data.json');
const PUBLIC_DIR = path.join(__dirname, 'public');
const SHIFTS = {
  morning: { label: 'شفت الصباح', start: '05:00', end: '14:00', hours: 9 },
  evening: { label: 'شفت المساء', start: '13:00', end: '22:00', hours: 9 },
  night: { label: 'شفت الليل', start: '21:00', end: '06:00', hours: 9 },
};
const GRACE_MINUTES = 15;
const DEFAULT_SETTINGS = {
  shopLat: 21.402602, shopLng: 39.792198, radiusMeters: 30,
  testMode: null, // {lat,lng,expiresAt}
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
    catch { jsonDb = { employees: [], checkins: [], settings: { ...DEFAULT_SETTINGS }, seq: 1 }; }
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
}
async function getSettings() {
  if (!pool) return { ...DEFAULT_SETTINGS, ...loadJson().settings };
  const r = await pool.query("SELECT value FROM settings WHERE key='main'");
  return { ...DEFAULT_SETTINGS, ...(r.rows[0] ? r.rows[0].value : {}) };
}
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
  let rows;
  if (!pool) {
    const db = loadJson();
    rows = db.checkins.map(c => ({ ...c, employee_name: (db.employees.find(e => e.id === c.employee_id) || {}).name || '', mobile: (db.employees.find(e => e.id === c.employee_id) || {}).mobile || '' }));
  } else {
    rows = (await pool.query(`SELECT c.*, e.name AS employee_name, e.mobile FROM checkins c
      JOIN employees e ON e.id=c.employee_id ORDER BY c.checked_at`)).rows;
  }
  rows.sort((a, b) => new Date(a.checked_at) - new Date(b.checked_at));
  // duration stops when next employee (same test/real stream) checks in
  return rows.map((c, i) => {
    const next = rows.slice(i + 1).find(x => !!x.is_test === !!c.is_test);
    const start = new Date(c.checked_at);
    const shiftEnd = new Date(start.getTime() + SHIFTS[c.shift].hours * 3600e3);
    const end = next ? new Date(next.checked_at) : null;
    const durationMinutes = end ? Math.max(0, Math.round((Math.min(end, shiftEnd) - start) / 60000)) : null;
    return { ...c, duration_minutes: durationMinutes, ended_at: end ? end.toISOString() : null };
  });
}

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
  const [h, m] = SHIFTS[shiftKey].start.split(':').map(Number);
  const riyadh = new Date(now.getTime() + 3 * 3600e3);
  let best = null;
  for (const dayOffset of [-1, 0, 1]) {
    const cand = Date.UTC(riyadh.getUTCFullYear(), riyadh.getUTCMonth(), riyadh.getUTCDate() + dayOffset, h, m) - 3 * 3600e3;
    if (cand <= now.getTime() + 2 * 3600e3 && (!best || cand > best)) best = cand;
  }
  const afterStart = Math.floor((now.getTime() - best) / 60000);
  return Math.max(0, afterStart - GRACE_MINUTES);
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

async function handler(req, res) {
  const url = new URL(req.url, 'http://x');
  const p = url.pathname;
  try {
    if (p === '/api/config' && req.method === 'GET') {
      const s = await getSettings();
      const testActive = !!(s.testMode && new Date(s.testMode.expiresAt) > new Date());
      return send(res, 200, { shifts: SHIFTS, graceMinutes: GRACE_MINUTES, radiusMeters: s.radiusMeters, testMode: testActive, adminConfigured: !!ADMIN_PASSWORD });
    }
    if (p === '/api/register' && req.method === 'POST') {
      const { name, mobile } = await readBody(req);
      const mob = normalizeMobile(mobile);
      if (!name || !/^05\d{8}$/.test(mob)) return send(res, 400, { error: 'أدخل الاسم ورقم جوال صحيح يبدأ بـ 05' });
      const existing = await findEmployeeByMobile(mob);
      if (existing && existing.device_token_hash) return send(res, 409, { error: 'هذا الرقم مسجل على جهاز آخر. اطلب من المدير فصل الجهاز أولًا.' });
      const token = crypto.randomBytes(32).toString('hex');
      let emp;
      if (existing) { // unlinked by admin: rebind this device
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
    if (p === '/api/checkin' && req.method === 'POST') {
      const token = (req.headers.authorization || '').replace('Bearer ', '');
      const emp = token && await findEmployeeByTokenHash(sha256(token));
      if (!emp) return send(res, 401, { error: 'سجّل أولًا من هذا الجهاز' });
      const { shift, lat, lng, photo } = await readBody(req);
      if (!SHIFTS[shift]) return send(res, 400, { error: 'اختر الشفت' });
      if (typeof lat !== 'number' || typeof lng !== 'number') return send(res, 400, { error: 'الموقع مطلوب للتحضير' });
      if (!photo || !String(photo).startsWith('data:image/')) return send(res, 400, { error: 'صورة المحل مطلوبة للتحضير' });
      if (String(photo).length > 2.5 * 1024 * 1024) return send(res, 400, { error: 'الصورة كبيرة جدًا' });
      const s = await getSettings();
      const testActive = s.testMode && new Date(s.testMode.expiresAt) > new Date();
      const center = testActive ? s.testMode : { lat: s.shopLat, lng: s.shopLng };
      const distance = Math.round(haversine(lat, lng, center.lat, center.lng));
      if (distance > s.radiusMeters) return send(res, 403, { error: `أنت خارج نطاق المحل (${distance} متر، المسموح ${s.radiusMeters} متر)`, distance });
      const late = lateMinutes(shift);
      const row = await addCheckin({ employee_id: emp.id, shift, lat, lng, distance_m: distance, late_minutes: late, photo_data: photo, is_test: !!testActive });
      return send(res, 200, { ok: true, checked_at: row.checked_at, late_minutes: late, distance, is_test: !!testActive });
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
      if (!isAdmin(req)) return send(res, 401, { error: 'دخول المدير فقط' });
      if (p === '/api/admin/records' && req.method === 'GET') {
        const rows = await listCheckins();
        return send(res, 200, { records: rows.reverse() });
      }
      if (p === '/api/admin/employees' && req.method === 'GET') {
        const emps = await listEmployees();
        return send(res, 200, { employees: emps.map(e => ({ id: e.id, name: e.name, mobile: e.mobile, linked: !!e.device_token_hash, created_at: e.created_at })) });
      }
      if (p === '/api/admin/unlink' && req.method === 'POST') {
        const { id } = await readBody(req);
        return send(res, 200, { ok: await unlinkEmployee(Number(id)) });
      }
      if (p === '/api/admin/settings' && req.method === 'GET') return send(res, 200, await getSettings());
      if (p === '/api/admin/settings' && req.method === 'PUT') {
        const b = await readBody(req); const s = await getSettings();
        if (typeof b.shopLat === 'number') s.shopLat = b.shopLat;
        if (typeof b.shopLng === 'number') s.shopLng = b.shopLng;
        if (typeof b.radiusMeters === 'number' && b.radiusMeters >= 5 && b.radiusMeters <= 500) s.radiusMeters = b.radiusMeters;
        await setSettings(s); return send(res, 200, s);
      }
      if (p === '/api/admin/test-mode' && req.method === 'POST') {
        const { lat, lng } = await readBody(req);
        if (typeof lat !== 'number' || typeof lng !== 'number') return send(res, 400, { error: 'الموقع مطلوب' });
        const s = await getSettings();
        s.testMode = { lat, lng, expiresAt: new Date(Date.now() + 2 * 3600e3).toISOString() };
        await setSettings(s); return send(res, 200, { ok: true, expiresAt: s.testMode.expiresAt });
      }
      if (p === '/api/admin/test-mode' && req.method === 'DELETE') {
        const s = await getSettings(); s.testMode = null; await setSettings(s);
        return send(res, 200, { ok: true });
      }
      if (p === '/api/admin/export.csv' && req.method === 'GET') {
        const month = url.searchParams.get('month') || ''; // YYYY-MM in Riyadh time
        let rows = (await listCheckins()).filter(c => !c.is_test);
        if (/^\d{4}-\d{2}$/.test(month)) rows = rows.filter(c => new Date(new Date(c.checked_at).getTime() + 3 * 3600e3).toISOString().slice(0, 7) === month);
        const esc = v => `"${String(v ?? '').replace(/"/g, '""')}"`;
        const fmt = d => d ? new Date(new Date(d).getTime() + 3 * 3600e3).toISOString().replace('T', ' ').slice(0, 19) : '';
        const lines = [['الموظف', 'الجوال', 'الشفت', 'وقت التحضير', 'التأخير (دقيقة)', 'المسافة عن المحل (متر)', 'انتهى عند قدوم التالي', 'مدة الدوام (دقيقة)'].join(',')];
        for (const c of rows) lines.push([esc(c.employee_name), esc(c.mobile), esc(SHIFTS[c.shift].label), esc(fmt(c.checked_at)), c.late_minutes, c.distance_m, esc(fmt(c.ended_at)), c.duration_minutes ?? ''].join(','));
        return send(res, 200, '\ufeff' + lines.join('\r\n'), 'text/csv; charset=utf-8',
          { 'Content-Disposition': `attachment; filename="attendance-${month || 'all'}.csv"` });
      }
    }
    // static
    const file = p === '/' ? 'index.html' : p.slice(1);
    const full = path.join(PUBLIC_DIR, file);
    if (!full.startsWith(PUBLIC_DIR) || !fs.existsSync(full) || fs.statSync(full).isDirectory()) return send(res, 404, { error: 'not found' });
    const types = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.jpg': 'image/jpeg', '.png': 'image/png' };
    return send(res, 200, fs.readFileSync(full), types[path.extname(full)] || 'application/octet-stream');
  } catch (e) {
    console.error(e);
    return send(res, 500, { error: 'حدث خطأ، حاول مرة أخرى' });
  }
}

initDb().then(() => {
  http.createServer(handler).listen(PORT, () => console.log(`attendance-app on :${PORT} db=${pool ? 'postgres' : 'json-file'} admin=${ADMIN_PASSWORD ? 'set' : 'NOT SET'}`));
}).catch(e => { console.error('DB init failed', e); process.exit(1); });
