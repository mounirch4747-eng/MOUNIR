// Suivi Bancaire — serveur Express (stockage JSON, auth JWT, rôles admin/user,
// intégrations n8n (clé API + webhook sortant) et LibreChat (Actions OpenAPI)).
import express from 'express';
import jwt from 'jsonwebtoken';
import bcrypt from 'bcryptjs';
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const env = process.env;
const bool = (v, d = false) => (v == null || v === '' ? d : /^(1|true|yes|on)$/i.test(v));

/* ------------------------------ Configuration ------------------------------ */
const cfg = {
  port: Number(env.PORT || 3000),
  dataDir: env.DATA_DIR || path.join(__dirname, 'data'),
  publicUrl: (env.PUBLIC_URL || `http://localhost:${env.PORT || 3000}`).replace(/\/+$/, ''),
  jwtSecret: env.JWT_SECRET || '',
  sessionHours: Number(env.SESSION_HOURS || 12),
  cookieSecure: bool(env.COOKIE_SECURE, false),
  cookieSameSite: env.COOKIE_SAMESITE || 'Lax', // 'None' si intégré en iframe (nécessite COOKIE_SECURE=true)
  trustProxy: env.TRUST_PROXY || '',
  frameAncestors: env.FRAME_ANCESTORS || "'self'", // ex: "'self' https://chat.mondomaine.com"
  adminUsername: env.ADMIN_USERNAME || 'admin',
  adminPassword: env.ADMIN_PASSWORD || '',
  defaultCurrency: (env.DEFAULT_CURRENCY || 'DZD').toUpperCase(),
  lowBalance: env.LOW_BALANCE_THRESHOLD !== undefined && env.LOW_BALANCE_THRESHOLD !== '' ? Number(env.LOW_BALANCE_THRESHOLD) : null,
  seedBanks: bool(env.SEED_BANKS, true),
  n8nKey: env.N8N_API_KEY || '',
  n8nWebhook: env.N8N_WEBHOOK_URL || '',
  n8nWebhookSecret: env.N8N_WEBHOOK_SECRET || '',
  librechatKey: env.LIBRECHAT_API_KEY || '',
};

if (cfg.jwtSecret.length < 32) {
  console.error('JWT_SECRET manquant ou trop court (32 caractères minimum). Voir README-MODIFICATIONS.md.');
  process.exit(1);
}

/* -------------------------------- Stockage --------------------------------- */
fs.mkdirSync(cfg.dataDir, { recursive: true });
const DB_FILE = path.join(cfg.dataDir, 'db.json');
let db = { users: [], banks: [], accounts: [], transactions: [] };
if (fs.existsSync(DB_FILE)) {
  db = { ...db, ...JSON.parse(fs.readFileSync(DB_FILE, 'utf8')) };
}
function save() {
  const tmp = DB_FILE + '.tmp';
  fs.writeFileSync(tmp, JSON.stringify(db));
  fs.renameSync(tmp, DB_FILE);
}
const uid = () => crypto.randomUUID();
const now = () => new Date().toISOString();

/* --------------------------------- Helpers --------------------------------- */
class HttpError extends Error {
  constructor(status, message) { super(message); this.status = status; }
}
const bad = (m) => new HttpError(400, m);
const safeEq = (a, b) => {
  const x = Buffer.from(String(a)), y = Buffer.from(String(b));
  return x.length === y.length && crypto.timingSafeEqual(x, y);
};
const toNum = (v) => {
  if (v === '' || v == null) return NaN;
  return Number(String(v).replace(/\s/g, '').replace(',', '.'));
};
const round2 = (n) => Math.round((n + Number.EPSILON) * 100) / 100;
const isDate = (s) => /^\d{4}-\d{2}-\d{2}$/.test(s) && !Number.isNaN(Date.parse(s));
const pubUser = (u) => ({ id: u.id, username: u.username, displayName: u.displayName || u.username, role: u.role, active: u.active, createdAt: u.createdAt });
const str = (v, max = 200) => String(v ?? '').trim().slice(0, max);

function balanceOf(acc) {
  let b = acc.openingBalance || 0;
  for (const t of db.transactions) if (t.accountId === acc.id) b += (t.credit || 0) - (t.debit || 0);
  return round2(b);
}
const bankOf = (id) => db.banks.find((b) => b.id === id);
const accountView = (a) => ({
  ...a,
  balance: balanceOf(a),
  bankName: bankOf(a.bankId)?.name || '?',
  ownerName: db.users.find((u) => u.id === a.ownerId)?.username || '?',
});
const txView = (t) => {
  const a = db.accounts.find((x) => x.id === t.accountId);
  return { ...t, accountLabel: a?.label || '?', accountNumber: a?.number || '', bankName: a ? bankOf(a.bankId)?.name || '?' : '?', currency: a?.currency || cfg.defaultCurrency };
};
const visibleAccounts = (u) => (u.role === 'admin' || u.service ? db.accounts : db.accounts.filter((a) => a.ownerId === u.id));

function emit(event, data) {
  if (!cfg.n8nWebhook) return;
  fetch(cfg.n8nWebhook, {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'x-webhook-secret': cfg.n8nWebhookSecret },
    body: JSON.stringify({ event, at: now(), data }),
    signal: AbortSignal.timeout(8000),
  }).catch((e) => console.warn('[webhook n8n]', e.message));
}

function createTx(acc, input, source) {
  const date = str(input.date) || new Date().toISOString().slice(0, 10);
  if (!isDate(date)) throw bad('Date invalide (format AAAA-MM-JJ)');
  const label = str(input.label, 300);
  if (!label) throw bad('Libellé requis');
  let debit = 0, credit = 0;
  if (input.amount !== undefined && input.amount !== '' && input.amount !== null) {
    const a = toNum(input.amount);
    if (!Number.isFinite(a) || a === 0) throw bad('Montant invalide');
    if (a > 0) credit = a; else debit = -a;
  } else {
    debit = input.debit === undefined || input.debit === '' ? 0 : toNum(input.debit);
    credit = input.credit === undefined || input.credit === '' ? 0 : toNum(input.credit);
    if (!Number.isFinite(debit) || !Number.isFinite(credit) || debit < 0 || credit < 0) throw bad('Montants invalides');
    if ((debit > 0) === (credit > 0)) throw bad('Renseigner soit un débit, soit un crédit');
  }
  const tx = {
    id: uid(), accountId: acc.id, date, label,
    reference: str(input.reference, 100),
    debit: round2(debit), credit: round2(credit),
    reconciled: !!input.reconciled, source, createdAt: now(),
  };
  db.transactions.push(tx);
  return tx;
}
function afterTx(acc, tx) {
  const balance = balanceOf(acc);
  emit('transaction.created', { transaction: txView(tx), balance });
  const thr = acc.alertThreshold ?? cfg.lowBalance;
  if (thr !== null && thr !== undefined && tx.debit > 0 && balance < thr) {
    emit('account.low_balance', { account: accountView(acc), threshold: thr, balance });
  }
}

/* ---------------------------------- App ------------------------------------ */
const app = express();
app.disable('x-powered-by');
if (cfg.trustProxy) app.set('trust proxy', /^\d+$/.test(cfg.trustProxy) ? Number(cfg.trustProxy) : cfg.trustProxy);
app.use(express.json({ limit: '2mb' }));
app.use((req, res, next) => {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('Referrer-Policy', 'same-origin');
  res.setHeader('Content-Security-Policy', `default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; connect-src 'self'; frame-ancestors ${cfg.frameAncestors}`);
  next();
});

/* --- Rate limit login (mémoire) --- */
const attempts = new Map();
function loginLimit(req, res, next) {
  const k = req.ip, t = Date.now();
  const e = attempts.get(k);
  if (e && e.reset > t && e.n >= 10) return res.status(429).json({ error: 'Trop de tentatives, réessayez dans quelques minutes' });
  if (!e || e.reset <= t) attempts.set(k, { n: 0, reset: t + 15 * 60 * 1000 });
  req.attemptKey = k;
  next();
}
setInterval(() => { const t = Date.now(); for (const [k, v] of attempts) if (v.reset <= t) attempts.delete(k); }, 10 * 60 * 1000).unref();

/* --- Authentification --- */
function readCookie(req, name) {
  const c = req.headers.cookie || '';
  for (const p of c.split(';')) {
    const i = p.indexOf('=');
    if (i > 0 && p.slice(0, i).trim() === name) return decodeURIComponent(p.slice(i + 1).trim());
  }
  return '';
}
function setSession(res, token, maxAge) {
  const parts = [`token=${encodeURIComponent(token)}`, 'Path=/', 'HttpOnly', `SameSite=${cfg.cookieSameSite}`, `Max-Age=${maxAge}`];
  if (cfg.cookieSecure || cfg.cookieSameSite === 'None') parts.push('Secure');
  res.setHeader('Set-Cookie', parts.join('; '));
}
function authUser(req, res, next) {
  try {
    const payload = jwt.verify(readCookie(req, 'token'), cfg.jwtSecret);
    const u = db.users.find((x) => x.id === payload.sub);
    if (!u || !u.active || (u.tokenVersion || 0) !== payload.v) throw new Error('session');
    if (!['GET', 'HEAD', 'OPTIONS'].includes(req.method) && req.get('x-requested-with') !== 'fetch') {
      return res.status(403).json({ error: 'Requête refusée' });
    }
    req.user = u;
    next();
  } catch {
    res.status(401).json({ error: 'Non authentifié' });
  }
}
const adminOnly = (req, res, next) => (req.user.role === 'admin' ? next() : res.status(403).json({ error: 'Réservé aux administrateurs' }));

// Clés d'API : N8N_API_KEY (lecture + écriture) et LIBRECHAT_API_KEY (lecture seule).
// Acceptées via "x-api-key: <clé>" ou "Authorization: Bearer <clé>".
function authService(req, res, next) {
  const cands = [req.get('x-api-key'), (req.get('authorization') || '').replace(/^Bearer\s+/i, '')].filter(Boolean);
  for (const c of cands) {
    if (cfg.n8nKey && safeEq(c, cfg.n8nKey)) { req.user = { id: 'svc-n8n', username: 'n8n', role: 'service', service: true, write: true }; return next(); }
    if (cfg.librechatKey && safeEq(c, cfg.librechatKey)) { req.user = { id: 'svc-librechat', username: 'librechat', role: 'service', service: true, write: false }; return next(); }
  }
  res.status(401).json({ error: 'Clé API invalide ou absente' });
}
const serviceWrite = (req, res, next) => (req.user.write ? next() : res.status(403).json({ error: 'Cette clé est en lecture seule' }));

/* ------------------------------- Routes : santé ----------------------------- */
app.get('/api/health', (req, res) => res.json({ ok: true }));

/* ------------------------------- Routes : auth ------------------------------ */
const DUMMY_HASH = bcrypt.hashSync('dummy-password', 10);
app.post('/api/auth/login', loginLimit, (req, res) => {
  const { username, password } = req.body || {};
  const u = db.users.find((x) => x.username.toLowerCase() === String(username || '').toLowerCase());
  const ok = bcrypt.compareSync(String(password || ''), u ? u.passwordHash : DUMMY_HASH) && u && u.active;
  if (!ok) {
    const e = attempts.get(req.attemptKey); if (e) e.n++;
    return res.status(401).json({ error: 'Identifiants invalides' });
  }
  attempts.delete(req.attemptKey);
  const token = jwt.sign({ sub: u.id, v: u.tokenVersion || 0 }, cfg.jwtSecret, { expiresIn: `${cfg.sessionHours}h` });
  setSession(res, token, cfg.sessionHours * 3600);
  res.json({ user: pubUser(u) });
});
app.post('/api/auth/logout', (req, res) => { setSession(res, '', 0); res.json({ ok: true }); });
app.get('/api/auth/me', authUser, (req, res) => res.json({ user: pubUser(req.user), defaultCurrency: cfg.defaultCurrency }));
app.post('/api/auth/password', authUser, (req, res) => {
  const { current, next } = req.body || {};
  if (!bcrypt.compareSync(String(current || ''), req.user.passwordHash)) throw bad('Mot de passe actuel incorrect');
  if (String(next || '').length < 8) throw bad('Nouveau mot de passe : 8 caractères minimum');
  req.user.passwordHash = bcrypt.hashSync(String(next), 10);
  req.user.tokenVersion = (req.user.tokenVersion || 0) + 1;
  save();
  const token = jwt.sign({ sub: req.user.id, v: req.user.tokenVersion }, cfg.jwtSecret, { expiresIn: `${cfg.sessionHours}h` });
  setSession(res, token, cfg.sessionHours * 3600);
  res.json({ ok: true });
});

/* ------------------------------ Routes : banques ---------------------------- */
app.get('/api/banks', authUser, (req, res) => res.json({ items: db.banks }));
app.post('/api/banks', authUser, adminOnly, (req, res) => {
  const name = str(req.body.name, 120);
  if (!name) throw bad('Nom requis');
  if (db.banks.some((b) => b.name.toLowerCase() === name.toLowerCase())) throw bad('Cette banque existe déjà');
  const b = { id: uid(), name, code: str(req.body.code, 20), notes: str(req.body.notes, 500), createdAt: now() };
  db.banks.push(b); save(); res.status(201).json(b);
});
app.put('/api/banks/:id', authUser, adminOnly, (req, res) => {
  const b = bankOf(req.params.id);
  if (!b) throw new HttpError(404, 'Banque introuvable');
  const name = str(req.body.name, 120) || b.name;
  if (db.banks.some((x) => x.id !== b.id && x.name.toLowerCase() === name.toLowerCase())) throw bad('Cette banque existe déjà');
  b.name = name; b.code = str(req.body.code ?? b.code, 20); b.notes = str(req.body.notes ?? b.notes, 500);
  save(); res.json(b);
});
app.delete('/api/banks/:id', authUser, adminOnly, (req, res) => {
  if (db.accounts.some((a) => a.bankId === req.params.id)) throw bad('Supprimez d\'abord les comptes de cette banque');
  db.banks = db.banks.filter((b) => b.id !== req.params.id); save(); res.json({ ok: true });
});

/* ------------------------------ Routes : comptes ---------------------------- */
function accountPayload(req, existing) {
  const b = req.body || {};
  const bankId = b.bankId ?? existing?.bankId;
  if (!bankOf(bankId)) throw bad('Banque invalide');
  const label = str(b.label ?? existing?.label, 120);
  if (!label) throw bad('Intitulé requis');
  const number = str(b.number ?? existing?.number, 60);
  if (number && db.accounts.some((a) => a.id !== existing?.id && a.number === number)) throw bad('Ce numéro de compte existe déjà');
  const currency = str(b.currency ?? existing?.currency ?? cfg.defaultCurrency, 3).toUpperCase() || cfg.defaultCurrency;
  const opening = b.openingBalance === undefined || b.openingBalance === '' ? existing?.openingBalance ?? 0 : toNum(b.openingBalance);
  if (!Number.isFinite(opening)) throw bad('Solde initial invalide');
  let alertThreshold = existing?.alertThreshold ?? null;
  if (b.alertThreshold !== undefined) {
    if (b.alertThreshold === '' || b.alertThreshold === null) alertThreshold = null;
    else { alertThreshold = toNum(b.alertThreshold); if (!Number.isFinite(alertThreshold)) throw bad('Seuil d\'alerte invalide'); }
  }
  let ownerId = existing?.ownerId ?? req.user.id;
  if (req.user.role === 'admin' && b.ownerId) {
    if (!db.users.some((u) => u.id === b.ownerId)) throw bad('Propriétaire invalide');
    ownerId = b.ownerId;
  }
  return { bankId, label, number, currency, openingBalance: round2(opening), alertThreshold, ownerId };
}
app.get('/api/accounts', authUser, (req, res) => res.json({ items: visibleAccounts(req.user).map(accountView) }));
app.post('/api/accounts', authUser, (req, res) => {
  const a = { id: uid(), ...accountPayload(req, null), createdAt: now() };
  db.accounts.push(a); save(); res.status(201).json(accountView(a));
});
function ownedAccount(req) {
  const a = db.accounts.find((x) => x.id === req.params.id);
  if (!a || (req.user.role !== 'admin' && a.ownerId !== req.user.id)) throw new HttpError(404, 'Compte introuvable');
  return a;
}
app.put('/api/accounts/:id', authUser, (req, res) => {
  const a = ownedAccount(req);
  Object.assign(a, accountPayload(req, a)); save(); res.json(accountView(a));
});
app.delete('/api/accounts/:id', authUser, (req, res) => {
  const a = ownedAccount(req);
  db.transactions = db.transactions.filter((t) => t.accountId !== a.id);
  db.accounts = db.accounts.filter((x) => x.id !== a.id); save(); res.json({ ok: true });
});

/* ----------------------------- Routes : mouvements -------------------------- */
function filterTx(accounts, q) {
  const ids = new Set(accounts.map((a) => a.id));
  const text = str(q.q).toLowerCase();
  const limit = Math.min(Number(q.limit) || 500, 5000);
  let items = db.transactions.filter((t) => ids.has(t.accountId));
  if (q.accountId) items = items.filter((t) => t.accountId === q.accountId);
  if (q.bankId) { const own = new Set(accounts.filter((a) => a.bankId === q.bankId).map((a) => a.id)); items = items.filter((t) => own.has(t.accountId)); }
  if (q.from) items = items.filter((t) => t.date >= q.from);
  if (q.to) items = items.filter((t) => t.date <= q.to);
  if (q.reconciled === 'true' || q.reconciled === 'false') items = items.filter((t) => t.reconciled === (q.reconciled === 'true'));
  if (text) items = items.filter((t) => (t.label + ' ' + t.reference).toLowerCase().includes(text));
  items.sort((a, b) => (b.date + b.createdAt).localeCompare(a.date + a.createdAt));
  return { total: items.length, items: items.slice(0, limit).map(txView) };
}
app.get('/api/transactions', authUser, (req, res) => res.json(filterTx(visibleAccounts(req.user), req.query)));
app.post('/api/transactions', authUser, (req, res) => {
  const a = db.accounts.find((x) => x.id === req.body.accountId);
  if (!a || (req.user.role !== 'admin' && a.ownerId !== req.user.id)) throw bad('Compte invalide');
  const tx = createTx(a, req.body, 'manuel');
  save(); afterTx(a, tx); res.status(201).json(txView(tx));
});
function ownedTx(req) {
  const t = db.transactions.find((x) => x.id === req.params.id);
  const a = t && db.accounts.find((x) => x.id === t.accountId);
  if (!t || !a || (req.user.role !== 'admin' && a.ownerId !== req.user.id)) throw new HttpError(404, 'Mouvement introuvable');
  return t;
}
app.put('/api/transactions/:id', authUser, (req, res) => {
  const t = ownedTx(req);
  const tmp = { debit: t.debit, credit: t.credit, date: t.date, label: t.label, reference: t.reference, ...req.body };
  const acc = db.accounts.find((x) => x.id === t.accountId);
  const idx = db.transactions.indexOf(t);
  db.transactions.splice(idx, 1);
  try {
    const n = createTx(acc, tmp, t.source);
    n.id = t.id; n.createdAt = t.createdAt; n.reconciled = req.body.reconciled === undefined ? t.reconciled : !!req.body.reconciled;
    db.transactions.splice(idx, 0, db.transactions.pop());
    save(); res.json(txView(n));
  } catch (e) { db.transactions.splice(idx, 0, t); throw e; }
});
app.delete('/api/transactions/:id', authUser, (req, res) => {
  const t = ownedTx(req);
  db.transactions = db.transactions.filter((x) => x.id !== t.id); save(); res.json({ ok: true });
});

/* ----------------------------- Routes : dashboard --------------------------- */
function summary(accounts) {
  const banks = db.banks.map((b) => {
    const accs = accounts.filter((a) => a.bankId === b.id).map(accountView);
    const balances = {};
    for (const a of accs) balances[a.currency] = round2((balances[a.currency] || 0) + a.balance);
    return { id: b.id, name: b.name, code: b.code, accounts: accs, balances };
  }).filter((b) => b.accounts.length);
  const totals = {};
  for (const b of banks) for (const [c, v] of Object.entries(b.balances)) totals[c] = round2((totals[c] || 0) + v);
  return { banks, totals };
}
app.get('/api/dashboard', authUser, (req, res) => {
  const accounts = visibleAccounts(req.user);
  res.json({ ...summary(accounts), recent: filterTx(accounts, { limit: 8 }).items });
});

/* ------------------------------ Routes : utilisateurs ----------------------- */
const activeAdmins = () => db.users.filter((u) => u.role === 'admin' && u.active);
app.get('/api/users', authUser, adminOnly, (req, res) => res.json({ items: db.users.map(pubUser) }));
app.post('/api/users', authUser, adminOnly, (req, res) => {
  const username = str(req.body.username, 50);
  if (!/^[A-Za-z0-9._@-]{3,50}$/.test(username)) throw bad('Identifiant : 3 à 50 caractères (lettres, chiffres, . _ @ -)');
  if (db.users.some((u) => u.username.toLowerCase() === username.toLowerCase())) throw bad('Identifiant déjà utilisé');
  if (String(req.body.password || '').length < 8) throw bad('Mot de passe : 8 caractères minimum');
  const role = req.body.role === 'admin' ? 'admin' : 'user';
  const u = { id: uid(), username, displayName: str(req.body.displayName, 80) || username, role, active: true, passwordHash: bcrypt.hashSync(String(req.body.password), 10), tokenVersion: 0, createdAt: now() };
  db.users.push(u); save();
  emit('user.created', { user: pubUser(u) });
  res.status(201).json(pubUser(u));
});
app.put('/api/users/:id', authUser, adminOnly, (req, res) => {
  const u = db.users.find((x) => x.id === req.params.id);
  if (!u) throw new HttpError(404, 'Utilisateur introuvable');
  const role = req.body.role ? (req.body.role === 'admin' ? 'admin' : 'user') : u.role;
  const active = req.body.active === undefined ? u.active : !!req.body.active;
  if (u.role === 'admin' && u.active && (role !== 'admin' || !active) && activeAdmins().length <= 1) throw bad('Il doit rester au moins un administrateur actif');
  u.role = role; u.active = active;
  if (req.body.displayName !== undefined) u.displayName = str(req.body.displayName, 80) || u.username;
  if (req.body.password) {
    if (String(req.body.password).length < 8) throw bad('Mot de passe : 8 caractères minimum');
    u.passwordHash = bcrypt.hashSync(String(req.body.password), 10);
  }
  if (req.body.password || !active || role !== u.role) u.tokenVersion = (u.tokenVersion || 0) + 1;
  save(); res.json(pubUser(u));
});
app.delete('/api/users/:id', authUser, adminOnly, (req, res) => {
  const u = db.users.find((x) => x.id === req.params.id);
  if (!u) throw new HttpError(404, 'Utilisateur introuvable');
  if (u.id === req.user.id) throw bad('Vous ne pouvez pas supprimer votre propre compte');
  if (u.role === 'admin' && u.active && activeAdmins().length <= 1) throw bad('Il doit rester au moins un administrateur actif');
  if (db.accounts.some((a) => a.ownerId === u.id)) throw bad('Cet utilisateur possède des comptes : réassignez-les ou supprimez-les d\'abord');
  db.users = db.users.filter((x) => x.id !== u.id); save(); res.json({ ok: true });
});

app.get('/api/integrations/info', authUser, adminOnly, (req, res) => res.json({
  publicUrl: cfg.publicUrl,
  n8nKeyConfigured: !!cfg.n8nKey,
  librechatKeyConfigured: !!cfg.librechatKey,
  webhookConfigured: !!cfg.n8nWebhook,
  lowBalance: cfg.lowBalance,
}));

/* --------------------- Routes : intégrations n8n / LibreChat ---------------- */
// Lecture (n8n + LibreChat) et écriture (n8n uniquement).
app.get('/api/integrations/summary', authService, (req, res) => res.json(summary(db.accounts)));
app.get('/api/integrations/accounts', authService, (req, res) => res.json({ items: db.accounts.map(accountView) }));
app.get('/api/integrations/transactions', authService, (req, res) => res.json(filterTx(db.accounts, req.query)));
app.post('/api/integrations/transactions', authService, serviceWrite, (req, res) => {
  const list = Array.isArray(req.body?.transactions) ? req.body.transactions : Array.isArray(req.body) ? req.body : [req.body];
  if (!list.length || list.length > 1000) throw bad('Entre 1 et 1000 mouvements par appel');
  const result = { created: 0, duplicates: 0, errors: [] };
  const touched = new Map();
  list.forEach((item, i) => {
    try {
      const acc = db.accounts.find((a) => (item.accountId && a.id === item.accountId) || (item.accountNumber && a.number === String(item.accountNumber)));
      if (!acc) throw new Error('Compte introuvable (accountId ou accountNumber)');
      const ref = str(item.reference, 100);
      if (ref && db.transactions.some((t) => t.accountId === acc.id && t.reference === ref)) { result.duplicates++; return; }
      const tx = createTx(acc, item, str(item.source, 40) || 'n8n');
      touched.set(tx.id, [acc, tx]); result.created++;
    } catch (e) { result.errors.push({ index: i, error: e.message }); }
  });
  if (result.created) save();
  for (const [acc, tx] of touched.values()) afterTx(acc, tx);
  res.status(result.created ? 201 : 200).json(result);
});

/* --------------------------- Spécification OpenAPI -------------------------- */
// À importer dans LibreChat : Agents > Actions > Import from URL => {PUBLIC_URL}/openapi.json
app.get('/openapi.json', (req, res) => {
  const qp = (name, description) => ({ name, in: 'query', required: false, description, schema: { type: 'string' } });
  res.json({
    openapi: '3.1.0',
    info: { title: 'Suivi Bancaire', version: '1.0.0', description: 'Consultation des banques, comptes, soldes et mouvements bancaires (lecture seule).' },
    servers: [{ url: cfg.publicUrl }],
    components: { securitySchemes: { bearerAuth: { type: 'http', scheme: 'bearer' } } },
    security: [{ bearerAuth: [] }],
    paths: {
      '/api/integrations/summary': { get: { operationId: 'getBankSummary', summary: 'Soldes par banque et par compte, totaux par devise', responses: { 200: { description: 'OK' } } } },
      '/api/integrations/accounts': { get: { operationId: 'listAccounts', summary: 'Liste des comptes bancaires avec leur solde', responses: { 200: { description: 'OK' } } } },
      '/api/integrations/transactions': {
        get: {
          operationId: 'searchTransactions', summary: 'Rechercher des mouvements bancaires',
          parameters: [qp('accountId', 'ID du compte'), qp('bankId', 'ID de la banque'), qp('from', 'Date début AAAA-MM-JJ'), qp('to', 'Date fin AAAA-MM-JJ'), qp('q', 'Texte recherché dans le libellé ou la référence'), qp('reconciled', 'true ou false'), qp('limit', 'Nombre max (défaut 500)')],
          responses: { 200: { description: 'OK' } },
        },
      },
    },
  });
});

/* --------------------------------- Frontend --------------------------------- */
app.get('/', (req, res) => res.sendFile(path.join(__dirname, 'index.html')));

app.use('/api', (req, res) => res.status(404).json({ error: 'Route introuvable' }));
app.use((err, req, res, next) => { // eslint-disable-line no-unused-vars
  if (err instanceof HttpError) return res.status(err.status).json({ error: err.message });
  if (err?.type === 'entity.parse.failed') return res.status(400).json({ error: 'JSON invalide' });
  console.error(err);
  res.status(500).json({ error: 'Erreur interne' });
});

/* --------------------------------- Démarrage -------------------------------- */
if (!db.users.length) {
  if (cfg.adminPassword.length < 8) {
    console.error('ADMIN_PASSWORD (8 caractères minimum) requis au premier démarrage pour créer le compte administrateur.');
    process.exit(1);
  }
  db.users.push({ id: uid(), username: cfg.adminUsername, displayName: 'Administrateur', role: 'admin', active: true, passwordHash: bcrypt.hashSync(cfg.adminPassword, 10), tokenVersion: 0, createdAt: now() });
  console.log(`Compte administrateur "${cfg.adminUsername}" créé.`);
}
if (!db.banks.length && cfg.seedBanks) {
  const seed = [['Banque Nationale d\'Algérie', 'BNA'], ['Banque Extérieure d\'Algérie', 'BEA'], ['Banque de l\'Agriculture et du Développement Rural', 'BADR'], ['Crédit Populaire d\'Algérie', 'CPA'], ['Banque de Développement Local', 'BDL'], ['CNEP-Banque', 'CNEP'], ['Algérie Poste (CCP)', 'CCP'], ['Société Générale Algérie', 'SGA'], ['BNP Paribas El Djazaïr', 'BNP'], ['Gulf Bank Algeria', 'AGB'], ['Al Baraka Bank', 'ABA'], ['Natixis Algérie', 'NAT']];
  for (const [name, code] of seed) db.banks.push({ id: uid(), name, code, notes: '', createdAt: now() });
}
save();
app.listen(cfg.port, () => console.log(`Suivi Bancaire en écoute sur le port ${cfg.port} (${cfg.publicUrl})`));
