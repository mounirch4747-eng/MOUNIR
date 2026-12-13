import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { DatabaseSync } from 'node:sqlite';
import ExcelJS from 'exceljs';
import PDFDocument from 'pdfkit';
import { getDocumentProxy } from 'unpdf';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const env = process.env;
const PORT = parseInt(env.PORT, 10) || 3000;
const KEY = env.API_KEY || 'change-me';
const ADMIN_USER = env.ADMIN_USER || 'admin';
const ADMIN_PASS = env.ADMIN_PASS || 'admin';
const INDEX_FILE = env.INDEX_FILE || path.join(__dirname, 'index.html');
const APP_VERSION = '1.0.0';

if (!env.ADMIN_PASS) {
  console.warn('[Suivi Bancaire] ADMIN_PASS non défini : mot de passe par défaut "admin". Changez-le en production.');
}

// ---------- Répertoire de données (Coolify /data ou ./data en local) ----------
let dataDir = env.DATA_DIR || '/data';
try {
  fs.mkdirSync(dataDir, { recursive: true });
  fs.accessSync(dataDir, fs.constants.W_OK);
} catch {
  dataDir = path.join(process.cwd(), 'data');
  fs.mkdirSync(dataDir, { recursive: true });
}
const uploadsDir = path.join(dataDir, 'uploads');
fs.mkdirSync(uploadsDir, { recursive: true });

// ---------- Authentification : cookie signé HttpOnly (30 jours) + Bearer API_KEY ----------
const AUTH_SECRET = crypto
  .createHash('sha256')
  .update(`${ADMIN_USER}:${ADMIN_PASS}:${env.SECRET_KEY || 'suivi-bancaire-v1-auth'}`)
  .digest();

const signPayload = (pl) => crypto.createHmac('sha256', AUTH_SECRET).update(pl).digest('base64url');
const makeToken = () => {
  const pl = Buffer.from(JSON.stringify({ u: ADMIN_USER, exp: Date.now() + 30 * 864e5 })).toString('base64url');
  return `${pl}.${signPayload(pl)}`;
};
const tokenUser = (t) => {
  if (!t || !t.includes('.')) return null;
  const [pl, s] = t.split('.');
  try {
    const expected = Buffer.from(signPayload(pl));
    const got = Buffer.from(s || '');
    if (expected.length !== got.length || !crypto.timingSafeEqual(expected, got)) return null;
    const obj = JSON.parse(Buffer.from(pl, 'base64url').toString());
    return obj.exp > Date.now() ? obj.u : null;
  } catch {
    return null;
  }
};
const parseCookies = (req) =>
  Object.fromEntries(
    (req.headers.cookie || '')
      .split(';')
      .map((x) => x.trim())
      .filter(Boolean)
      .map((x) => {
        const i = x.indexOf('=');
        return i < 0 ? [x, ''] : [x.slice(0, i), decodeURIComponent(x.slice(i + 1))];
      })
  );
const isAuthed = (req, q) =>
  req.headers.authorization === 'Bearer ' + KEY ||
  q.get('key') === KEY ||
  !!tokenUser(parseCookies(req).sb_auth);

const currentUser = (req) => tokenUser(parseCookies(req).sb_auth) || ADMIN_USER;

// ---------- Page de connexion (design SaaS UI kit) ----------
const LOGIN_PAGE = (err = '') => `<!doctype html>
<html lang="fr">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Suivi Bancaire — Connexion</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400..800&display=swap" rel="stylesheet">
<style>
*{box-sizing:border-box;margin:0;padding:0}
body{min-height:100vh;display:grid;place-items:center;font-family:"Inter",-apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,sans-serif;font-feature-settings:"cv11","ss01";background:linear-gradient(155deg,#07080d 0%,#0c0f1c 55%,#1a1f38 100%);color:#e6e8ee;padding:20px}
.c{width:100%;max-width:390px;background:#fff;color:#0f172a;border-radius:20px;padding:36px 32px 30px;box-shadow:0 30px 80px rgba(0,0,0,.5),0 2px 8px rgba(0,0,0,.25)}
.lg{width:46px;height:46px;border-radius:14px;background:linear-gradient(135deg,#4f46e5,#6366f1);display:grid;place-items:center;margin:0 auto 16px;color:#fff;box-shadow:0 10px 25px rgba(79,70,229,.35)}
h1{font-size:21px;font-weight:700;text-align:center;letter-spacing:-.02em}
.sub{text-align:center;color:#64748b;font-size:13px;margin:4px 0 24px}
label{display:block;font-size:12px;font-weight:600;color:#334155;margin:0 0 6px}
input{width:100%;padding:11px 13px;border:1px solid #e2e5ed;border-radius:10px;font-size:14px;font-family:inherit;outline:none;transition:border-color .15s,box-shadow .15s;margin-bottom:14px;background:#fbfbfd}
input:focus{border-color:#4f46e5;box-shadow:0 0 0 3px rgba(79,70,229,.12);background:#fff}
button{width:100%;padding:11px 16px;border:0;border-radius:10px;background:#4f46e5;color:#fff;font-size:14px;font-weight:600;font-family:inherit;cursor:pointer;transition:background .15s;margin-top:4px}
button:hover{background:#4338ca}
.err{background:#fef2f2;color:#dc2626;border:1px solid #fecaca;padding:10px 12px;border-radius:10px;font-size:13px;margin-bottom:16px;text-align:center}
.ft{text-align:center;font-size:11.5px;color:#94a3b8;margin-top:22px;padding-top:16px;border-top:1px solid #eceef3}
</style>
</head>
<body>
<form class="c" method="POST" action="/login">
  <div class="lg">
    <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 21h18"/><path d="M3 10h18"/><path d="M5 6l7-3 7 3"/><path d="M4 10v11"/><path d="M20 10v11"/><path d="M8 14v3"/><path d="M12 14v3"/><path d="M16 14v3"/></svg>
  </div>
  <h1>Suivi Bancaire</h1>
  <p class="sub">Gestion des comptes, relevés &amp; archive des chèques</p>
  ${err ? `<div class="err">${err}</div>` : ''}
  <label for="u">Identifiant</label>
  <input id="u" name="user" type="text" autocomplete="username" required autofocus>
  <label for="p">Mot de passe</label>
  <input id="p" name="pass" type="password" autocomplete="current-password" required>
  <button type="submit">Se connecter</button>
  <div class="ft">Réalisé par Mounir Chellat · v${APP_VERSION}</div>
</form>
</body>
</html>`;

// ---------- Base de données : PostgreSQL (DATABASE_URL/POSTGRES_URL) ou SQLite natif (node:sqlite) ----------
const PGURL = env.POSTGRES_URL || env.DATABASE_URL || env.PG_URL || '';
let DIALECT = 'sqlite';
let pool = null;
let db = null;

if (PGURL) {
  let pg;
  try {
    pg = (await import('pg')).default;
  } catch {
    throw new Error('DATABASE_URL est défini mais le paquet pg est absent.');
  }
  pool = new pg.Pool({
    connectionString: PGURL,
    max: 8,
    idleTimeoutMillis: 30000,
    ssl: /sslmode=(require|true)|ssl=true/.test(PGURL) ? { rejectUnauthorized: false } : undefined,
  });
  DIALECT = 'postgres';
  let lastErr = null;
  for (let i = 0; i < 10; i++) {
    try {
      await pool.query('SELECT 1');
      lastErr = null;
      break;
    } catch (e) {
      lastErr = e;
      console.error(`[Suivi Bancaire] PostgreSQL injoignable (${i + 1}/10) : ${e.message}`);
      await new Promise((r) => setTimeout(r, 3000));
    }
  }
  if (lastErr) throw new Error('PostgreSQL injoignable : ' + lastErr.message);
} else {
  const dbPath = path.join(dataDir, 'suivi-bancaire.db');
  db = new DatabaseSync(dbPath);
  db.exec('PRAGMA journal_mode = WAL; PRAGMA foreign_keys = ON;');
}

const nowIso = () => new Date().toISOString();
const todayIso = () => new Date().toISOString().slice(0, 10);

const buildDDL = (dialect) => {
  const ID = dialect === 'postgres' ? 'SERIAL PRIMARY KEY' : 'INTEGER PRIMARY KEY AUTOINCREMENT';
  const REAL = dialect === 'postgres' ? 'DOUBLE PRECISION' : 'REAL';
  const TS = dialect === 'postgres' ? 'TEXT DEFAULT CURRENT_TIMESTAMP' : "TEXT DEFAULT (datetime('now'))";
  return [
    `CREATE TABLE IF NOT EXISTS comptes (
      id ${ID},
      nom TEXT NOT NULL,
      banque TEXT NOT NULL,
      numero_compte TEXT DEFAULT '',
      agence TEXT DEFAULT '',
      devise TEXT DEFAULT 'DZD',
      solde_initial ${REAL} DEFAULT 0,
      solde_releve ${REAL},
      solde_releve_date TEXT,
      actif INTEGER DEFAULT 1,
      created_at ${TS},
      updated_at ${TS}
    )`,
    `CREATE TABLE IF NOT EXISTS imports (
      id ${ID},
      compte_id INTEGER,
      filename TEXT NOT NULL,
      file_type TEXT NOT NULL,
      target TEXT NOT NULL DEFAULT 'operations',
      total_rows INTEGER DEFAULT 0,
      imported_rows INTEGER DEFAULT 0,
      skipped_duplicates INTEGER DEFAULT 0,
      warning_count INTEGER DEFAULT 0,
      solde_releve_extrait ${REAL},
      warnings_json TEXT DEFAULT '[]',
      created_at ${TS}
    )`,
    `CREATE TABLE IF NOT EXISTS operations (
      id ${ID},
      compte_id INTEGER NOT NULL,
      import_id INTEGER,
      date_op TEXT NOT NULL,
      date_valeur TEXT,
      libelle TEXT NOT NULL,
      reference TEXT DEFAULT '',
      cheque_numero TEXT DEFAULT '',
      type_op TEXT DEFAULT 'Autre',
      categorie TEXT DEFAULT '',
      debit ${REAL} DEFAULT 0,
      credit ${REAL} DEFAULT 0,
      solde_ligne ${REAL},
      rapproche INTEGER DEFAULT 0,
      cheque_id INTEGER,
      dedupe_hash TEXT,
      notes TEXT DEFAULT '',
      created_at ${TS}
    )`,
    `CREATE TABLE IF NOT EXISTS cheques (
      id ${ID},
      numero TEXT NOT NULL,
      compte_id INTEGER,
      banque_emettrice TEXT DEFAULT '',
      sens TEXT NOT NULL DEFAULT 'emis',
      beneficiaire TEXT NOT NULL,
      objet TEXT DEFAULT '',
      montant ${REAL} NOT NULL DEFAULT 0,
      date_emission TEXT,
      date_echeance TEXT,
      date_encaissement TEXT,
      statut TEXT NOT NULL DEFAULT 'emis',
      operation_id INTEGER,
      scan_filename TEXT,
      scan_mime TEXT,
      scan_path TEXT,
      notes TEXT DEFAULT '',
      created_at ${TS},
      updated_at ${TS}
    )`,
    `CREATE TABLE IF NOT EXISTS cheque_historique (
      id ${ID},
      cheque_id INTEGER NOT NULL,
      ancien_statut TEXT,
      nouveau_statut TEXT NOT NULL,
      motif TEXT DEFAULT '',
      source TEXT DEFAULT 'manuel',
      utilisateur TEXT DEFAULT 'admin',
      created_at ${TS}
    )`,
    `CREATE TABLE IF NOT EXISTS settings (
      key TEXT PRIMARY KEY,
      value TEXT
    )`,
    `CREATE INDEX IF NOT EXISTS idx_ops_compte_date ON operations(compte_id, date_op)`,
    `CREATE INDEX IF NOT EXISTS idx_ops_dedupe ON operations(dedupe_hash)`,
    `CREATE INDEX IF NOT EXISTS idx_ops_cheque_num ON operations(cheque_numero)`,
    `CREATE INDEX IF NOT EXISTS idx_cheques_numero ON cheques(numero)`,
    `CREATE INDEX IF NOT EXISTS idx_cheques_statut ON cheques(statut)`,
    `CREATE INDEX IF NOT EXISTS idx_cheques_echeance ON cheques(date_echeance)`,
    `CREATE INDEX IF NOT EXISTS idx_hist_cheque ON cheque_historique(cheque_id)`,
  ];
};

const toPgQuery = (sql) => {
  let i = 0;
  return sql.replace(/\?/g, () => `$${++i}`);
};

const all = async (sql, ...params) => {
  if (DIALECT === 'sqlite') {
    return db.prepare(sql).all(...params);
  }
  const r = await pool.query(toPgQuery(sql), params);
  return r.rows;
};

const one = async (sql, ...params) => {
  const rows = await all(sql, ...params);
  return rows[0] || null;
};

const run = async (sql, ...params) => {
  if (DIALECT === 'sqlite') {
    const info = db.prepare(sql).run(...params);
    return { changes: Number(info.changes || 0), lastInsertRowid: Number(info.lastInsertRowid || 0) };
  }
  let q = toPgQuery(sql);
  if (/^\s*INSERT\s+INTO\s+(comptes|imports|operations|cheques|cheque_historique)\b/i.test(sql) && !/RETURNING/i.test(sql)) {
    q += ' RETURNING id';
  }
  const r = await pool.query(q, params);
  return { changes: r.rowCount || 0, lastInsertRowid: r.rows[0]?.id ? Number(r.rows[0].id) : 0 };
};

// Initialisation du schéma
for (const stmt of buildDDL(DIALECT)) {
  if (DIALECT === 'sqlite') db.exec(stmt);
  else await pool.query(stmt);
}

const DEFAULT_SETTINGS = {
  entreprise_nom: 'Mounir Chellat',
  alerte_echeance_jours: '7',
  alerte_ecart_seuil: '0.01',
  devise_defaut: 'DZD',
};

const getSetting = async (k) => {
  const row = await one('SELECT value FROM settings WHERE key = ?', k);
  return row ? row.value : DEFAULT_SETTINGS[k] ?? '';
};

const setSetting = async (k, v) => {
  await run(
    'INSERT INTO settings(key, value) VALUES(?, ?) ON CONFLICT(key) DO UPDATE SET value = excluded.value',
    k,
    String(v ?? '')
  );
};

const getAllSettings = async () => {
  const rows = await all('SELECT key, value FROM settings');
  const map = { ...DEFAULT_SETTINGS };
  for (const r of rows) map[r.key] = r.value;
  return map;
};

for (const [k, v] of Object.entries(DEFAULT_SETTINGS)) {
  const cur = await one('SELECT key FROM settings WHERE key = ?', k);
  if (!cur) await setSetting(k, v);
}

// ---------- Constantes métier ----------
const BANQUES_ALGERIE = [
  'BNA',
  'BEA',
  'CPA',
  'BDL',
  'BADR',
  'CNEP',
  'AGB',
  'Société Générale Algérie',
  'Natixis Algérie',
  'Al Baraka',
  'Trust Bank',
  'Housing Bank',
  'BNP Paribas El Djazaïr',
  'Fransabank',
  'Salam Bank',
  'CCP / Algérie Poste',
  'Autre',
];

const TYPES_OP = [
  'Chèque',
  'Virement',
  'Versement',
  'Retrait',
  'Frais bancaires',
  'Prélèvement',
  'Effet',
  'Autre',
];

const STATUTS_CHEQUE = ['emis', 'presente', 'encaisse', 'rejete', 'annule'];
const STATUT_LABELS = {
  emis: 'Émis',
  presente: "Présenté à l'encaissement",
  encaisse: 'Encaissé / Payé',
  rejete: 'Rejeté',
  annule: 'Annulé',
};

// ---------- Utilitaires de parsing (dates & nombres locaux, chèques, déduplication) ----------
const FR_MONTHS = {
  jan: 1, janv: 1, janvier: 1,
  fev: 2, fevr: 2, fevrier: 2,
  mar: 3, mars: 3,
  avr: 4, avril: 4,
  mai: 5,
  juin: 6, jun: 6,
  juil: 7, juill: 7, juillet: 7, jul: 7,
  aou: 8, aout: 8, aug: 8,
  sep: 9, sept: 9, septembre: 9,
  oct: 10, octobre: 10,
  nov: 11, novembre: 11,
  dec: 12, decembre: 12,
};

const stripAccents = (s) =>
  String(s || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');

const pad2 = (n) => String(n).padStart(2, '0');

const validYMD = (y, m, d) => {
  if (!Number.isInteger(y) || !Number.isInteger(m) || !Number.isInteger(d)) return null;
  if (y < 1990 || y > 2099 || m < 1 || m > 12 || d < 1 || d > 31) return null;
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() + 1 !== m || dt.getUTCDate() !== d) return null;
  return `${y}-${pad2(m)}-${pad2(d)}`;
};

function parseLocalDate(raw) {
  if (raw === null || raw === undefined || raw === '') return null;
  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    return validYMD(raw.getUTCFullYear(), raw.getUTCMonth() + 1, raw.getUTCDate());
  }
  if (typeof raw === 'number' && Number.isFinite(raw)) {
    // Numéro de série Excel (base 1899-12-30)
    if (raw > 25000 && raw < 80000) {
      const ms = Math.round((raw - 25569) * 86400 * 1000);
      const dt = new Date(ms);
      return validYMD(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
    }
    return null;
  }
  const s = String(raw).trim();
  if (!s) return null;

  // YYYY-MM-DD ou YYYY/MM/DD
  let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T\s].*)?$/);
  if (m) return validYMD(parseInt(m[1], 10), parseInt(m[2], 10), parseInt(m[3], 10));

  // DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY, DD/MM/YY
  m = s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$/);
  if (m) {
    let y = parseInt(m[3], 10);
    if (y < 100) y += y >= 70 ? 1900 : 2000;
    return validYMD(y, parseInt(m[2], 10), parseInt(m[1], 10));
  }

  // "15 nov. 2026" ou "3 décembre 2026"
  const norm = stripAccents(s).toLowerCase().replace(/\./g, ' ').replace(/\s+/g, ' ').trim();
  m = norm.match(/^(\d{1,2})\s+([a-z]+)\s+(\d{2,4})$/);
  if (m && FR_MONTHS[m[2]]) {
    let y = parseInt(m[3], 10);
    if (y < 100) y += 2000;
    return validYMD(y, FR_MONTHS[m[2]], parseInt(m[1], 10));
  }
  return null;
}

function parseLocalNumber(raw) {
  if (raw === null || raw === undefined || raw === '') return null;
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? { value: Math.round(raw * 100) / 100, dcHint: null } : null;
  }
  let s = String(raw).trim();
  if (!s) return null;

  let dcHint = null;
  if (/\b(CR|CRED|CREDIT|CRÉDIT)\b/i.test(s)) {
    dcHint = 'C';
    s = s.replace(/\b(CR|CRED|CREDIT|CRÉDIT)\b/gi, '');
  } else if (/\b(DB|DEB|DEBIT|DÉBIT|DR)\b/i.test(s)) {
    dcHint = 'D';
    s = s.replace(/\b(DB|DEB|DEBIT|DÉBIT|DR)\b/gi, '');
  }

  // Enlever devises
  s = s.replace(/\b(DZD|DA|EUR|USD|MAD|TND)\b/gi, '').replace(/[€$£]/g, '').trim();

  // Parenthèses comptables : (12 500,00) -> négatif
  let neg = false;
  if (/^\(.*\)$/.test(s)) {
    neg = true;
    s = s.slice(1, -1).trim();
  }
  if (s.startsWith('-')) {
    neg = true;
    s = s.slice(1).trim();
  } else if (s.endsWith('-')) {
    neg = true;
    s = s.slice(0, -1).trim();
  } else if (s.startsWith('+')) {
    s = s.slice(1).trim();
  }

  // Espaces insécables et normaux
  s = s.replace(/[\u00A0\u202F\s']/g, '');
  if (!s || !/^\d[\d.,]*$/.test(s)) return null;

  const hasComma = s.includes(',');
  const hasDot = s.includes('.');

  if (hasComma && hasDot) {
    // Le dernier séparateur est la décimale
    if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
      s = s.replace(/\./g, '').replace(',', '.');
    } else {
      s = s.replace(/,/g, '');
    }
  } else if (hasComma) {
    const parts = s.split(',');
    if (parts.length === 2 && parts[1].length <= 2) {
      s = parts[0] + '.' + parts[1];
    } else if (parts.every((p, idx) => idx === 0 || p.length === 3)) {
      s = parts.join('');
    } else {
      s = s.replace(',', '.');
    }
  } else if (hasDot) {
    const parts = s.split('.');
    if (parts.length > 2 || (parts.length === 2 && parts[1].length === 3 && parts[0].length >= 1)) {
      // ex: 1.250.000 ou 150.000 (séparateur de milliers)
      s = parts.join('');
    }
  }

  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  const val = Math.round((neg ? -num : num) * 100) / 100;
  return { value: val, dcHint };
}

function detectTypeOp(libelle = '', debit = 0, credit = 0) {
  const l = stripAccents(libelle).toLowerCase();
  if (/\b(cheque|chq|chk|ch\.?\s*n|remise\s+ch|paiement\s+ch|reglement\s+ch)\b/.test(l)) return 'Chèque';
  if (/\b(frais|commission|agio|tva\s+sur|tenue\s+de\s+compte|timbre|abonnement\s+banc)\b/.test(l)) return 'Frais bancaires';
  if (/\b(virement|vir\.?|ordre\s+de\s+vir|rtgs|arts)\b/.test(l)) return 'Virement';
  if (/\b(versement|vers\.?|depot\s+especes|remise\s+especes)\b/.test(l)) return 'Versement';
  if (/\b(retrait|gab|dab|especes\s+guichet|cib)\b/.test(l)) return 'Retrait';
  if (/\b(prelevement|prlv|domiciliation|sonelgaz|ade|algerie\s+telecom|cnas|casnos|impot)\b/.test(l)) return 'Prélèvement';
  if (/\b(effet|traite|billet\s+a\s+ordre|lcr)\b/.test(l)) return 'Effet';
  if (credit > 0 && debit === 0 && /\b(encaissement|recu)\b/.test(l)) return 'Virement';
  return 'Autre';
}

function extractChequeNumero(libelle = '', reference = '') {
  const combined = `${libelle} ${reference}`;
  const patterns = [
    /(?:ch[eèé]que|chq|chk|ch\.?)\s*(?:n[°o\.]*|num[eé]ro|#)?\s*[:\-]?\s*([0-9]{4,12})/i,
    /(?:remise|paiement|encaissement|rejet)\s+ch[eèé]?q?\.?\s*(?:n[°o\.]*)?\s*([0-9]{4,12})/i,
  ];
  for (const re of patterns) {
    const m = combined.match(re);
    if (m) return m[1];
  }
  if (/ch[eèé]q|chq|chk/i.test(libelle) && /^[0-9]{4,12}$/.test(String(reference || '').trim())) {
    return String(reference).trim();
  }
  return '';
}

function makeDedupeHash(compteId, dateOp, debit, credit, libelle) {
  const normLib = stripAccents(libelle).toLowerCase().replace(/\s+/g, ' ').trim();
  const raw = `${compteId}|${dateOp}|${Number(debit || 0).toFixed(2)}|${Number(credit || 0).toFixed(2)}|${normLib}`;
  return crypto.createHash('sha256').update(raw).digest('hex').slice(0, 24);
}

const fmtMoney = (n, dev = 'DZD') => {
  const v = Number(n || 0);
  const formatted = v
    .toFixed(2)
    .replace(/\B(?=(\d{3})+(?!\d))/g, ' ')
    .replace('.', ',');
  return dev === 'DZD' ? `${formatted} DA` : `${formatted} ${dev}`;
};

// ---------- Parseur PDF de relevés bancaires (multi-formats + détection d'anomalies) ----------
const DATE_TOKEN_RE = /\b(\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}|\d{4}[-/.]\d{1,2}[-/.]\d{1,2})\b/g;
const AMOUNT_TOKEN_RE = /(?:\(\s*)?[+-]?\d{1,3}(?:[\u00A0\u202F\s.,]\d{3})*(?:[.,]\d{1,2})(?:\s*\))?(?:\s*(?:CR|DB|DR|DA|DZD))?|[+-]?\d{4,}(?:[.,]\d{1,2})?(?:\s*(?:CR|DB|DR))?/gi;

function isCreditByKeyword(libelle) {
  const l = stripAccents(libelle).toLowerCase();
  if (/\b(vir\.?\s*recu|virement\s+recu|virement\s+client|versement|remise\s+cheque|remise\s+chq|encaissement|credit\s+|recette|avoir|remboursement)\b/.test(l)) {
    return true;
  }
  return false;
}

function isDebitByKeyword(libelle) {
  const l = stripAccents(libelle).toLowerCase();
  if (/\b(paiement\s+ch|reglement|frais|commission|agio|retrait|prelevement|prlv|virement\s+emis|vir\.?\s*emis|ordre\s+de\s+vir|fournisseur|timbre|tva|rejet)\b/.test(l)) {
    return true;
  }
  return false;
}

function isBoilerplateLine(text) {
  const l = stripAccents(text).toLowerCase().trim();
  if (!l || l.length < 3) return true;
  if (/^page\s+\d+\s*(\/|sur)\s*\d+$/i.test(l)) return true;
  if (/^(releve|extrait)\s+(bancaire|de\s+compte)/i.test(l)) return true;
  if (/^(banque|agence|rib|iban|swift|bic|titulaire|client|adresse|periode|devise|compte\s+n)\b/i.test(l)) return true;
  if (/^(date(\s+op)?\s+.*(libelle|designation|description|operation).*(debit|credit|montant|solde))/i.test(l)) return true;
  if (/^(total\s+(des\s+)?(mouvements|operations|debit|credit)|totaux\b|sous-total\b)/i.test(l)) return true;
  if (/^(ancien\s+solde|solde\s+(initial|precedent|au\s+debut|d'ouverture)|report\s+a\s+nouveau)/i.test(l)) return true;
  if (/^(ce\s+document|sauf\s+erreur|pour\s+toute\s+reclamation|si\s+vous\s+constatez)/i.test(l)) return true;
  return false;
}

async function parsePdfStatement(buffer) {
  const pdf = await getDocumentProxy(new Uint8Array(buffer));
  const numPages = pdf.numPages || 0;
  const rawLines = [];

  for (let p = 1; p <= numPages; p++) {
    const page = await pdf.getPage(p);
    const tc = await page.getTextContent();
    const rowBuckets = [];

    for (const item of tc.items) {
      const str = (item.str || '').replace(/\u00A0/g, ' ').trim();
      if (!str) continue;
      const x = Number(item.transform?.[4] ?? 0);
      const y = Number(item.transform?.[5] ?? 0);
      const w = Number(item.width ?? str.length * 5);

      let bucket = rowBuckets.find((b) => Math.abs(b.y - y) <= 3.5);
      if (!bucket) {
        bucket = { y, items: [] };
        rowBuckets.push(bucket);
      }
      bucket.items.push({ x, y, w, str });
    }

    rowBuckets.sort((a, b) => b.y - a.y);
    for (const bucket of rowBuckets) {
      bucket.items.sort((a, b) => a.x - b.x);
      // Fusionner les fragments très proches sur le même X
      const merged = [];
      for (const it of bucket.items) {
        const prev = merged[merged.length - 1];
        if (prev && it.x - (prev.x + prev.w) < 6) {
          prev.str = `${prev.str} ${it.str}`.replace(/\s+/g, ' ');
          prev.w = it.x + it.w - prev.x;
        } else {
          merged.push({ ...it });
        }
      }
      const text = merged.map((i) => i.str).join('  ').trim();
      rawLines.push({ page: p, lineNo: rawLines.length + 1, text, items: merged });
    }
  }

  // Détecter les positions X des colonnes Débit / Crédit / Solde depuis l'en-tête du tableau
  let colX = { debit: null, credit: null, solde: null, montant: null };
  for (const ln of rawLines) {
    const low = stripAccents(ln.text).toLowerCase();
    if (/(date|libelle|designation|operation)/.test(low) && /(debit|credit|montant|solde)/.test(low)) {
      for (const it of ln.items) {
        const t = stripAccents(it.str).toLowerCase();
        const cx = it.x + it.w / 2;
        if (/\bdebit\b/.test(t) && colX.debit === null) colX.debit = cx;
        if (/\bcredit\b/.test(t) && colX.credit === null) colX.credit = cx;
        if (/\bsolde\b/.test(t) && colX.solde === null) colX.solde = cx;
        if (/\bmontant\b/.test(t) && colX.montant === null) colX.montant = cx;
      }
    }
  }

  const operations = [];
  const warnings = [];
  let solde_releve_extrait = null;
  let solde_releve_date = null;
  let prevRunningBalance = null;

  for (const ln of rawLines) {
    const text = ln.text;
    const norm = stripAccents(text).toLowerCase();

    // Capturer ancien solde pour le calcul par delta de solde si disponible
    if (/(ancien\s+solde|solde\s+(initial|precedent|d'ouverture)|report\s+a\s+nouveau)/i.test(norm)) {
      const nums = [...text.matchAll(AMOUNT_TOKEN_RE)].map((m) => parseLocalNumber(m[0])).filter(Boolean);
      if (nums.length) prevRunningBalance = nums[nums.length - 1].value;
      continue;
    }

    // Capturer le nouveau solde / solde final du relevé
    if (/(nouveau\s+solde|solde\s+(final|de\s+cloture|fin\s+de\s+periode|au\s+\d|crediteur|debiteur))/i.test(norm)) {
      const dates = [...text.matchAll(DATE_TOKEN_RE)].map((m) => parseLocalDate(m[1])).filter(Boolean);
      const nums = [...text.matchAll(AMOUNT_TOKEN_RE)]
        .map((m) => ({ raw: m[0], parsed: parseLocalNumber(m[0]) }))
        .filter((x) => x.parsed && !/^\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}$/.test(x.raw));
      if (nums.length) {
        let val = nums[nums.length - 1].parsed.value;
        if (/solde\s+debiteur/i.test(norm) && val > 0) val = -val;
        solde_releve_extrait = val;
        if (dates.length) solde_releve_date = dates[dates.length - 1];
      } else {
        warnings.push({
          lineNo: ln.lineNo,
          page: ln.page,
          rawText: text,
          reason: 'Ligne de solde final détectée mais montant illisible.',
        });
      }
      continue;
    }

    if (isBoilerplateLine(text)) continue;

    // Extraire les dates sur la ligne
    const dateMatches = [...text.matchAll(DATE_TOKEN_RE)].map((m) => ({
      raw: m[0],
      index: m.index,
      iso: parseLocalDate(m[1]),
    }));

    const hasDatePattern = /\b\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}\b|\b\d{4}[-/.]\d{1,2}[-/.]\d{1,2}\b/.test(text);
    const validDates = dateMatches.filter((d) => d.iso);

    // Si la ligne commence par une date invalide (ex: 32/13/2026 ou date corrompue)
    if (hasDatePattern && validDates.length === 0) {
      warnings.push({
        lineNo: ln.lineNo,
        page: ln.page,
        rawText: text,
        reason: 'Format de date invalide ou illisible sur cette ligne.',
      });
      continue;
    }

    // Extraire les montants avec leur coordonnée X (en évitant les dates et numéros de chèque)
    const numericItems = [];
    for (const it of ln.items) {
      // Ignorer si c'est purement une date
      if (parseLocalDate(it.str)) continue;
      // Vérifier si l'item entier est un montant
      const pWhole = parseLocalNumber(it.str);
      if (pWhole && /[.,]\d{1,2}/.test(it.str)) {
        numericItems.push({ x: it.x + it.w / 2, raw: it.str, parsed: pWhole });
        continue;
      }
      // Sinon chercher les montants décimaux à la fin de l'item
      const subMatches = [...it.str.matchAll(AMOUNT_TOKEN_RE)].filter((m) => /[.,]\d{1,2}/.test(m[0]));
      for (const sm of subMatches) {
        const pSub = parseLocalNumber(sm[0]);
        if (pSub) {
          const frac = sm.index / Math.max(1, it.str.length);
          numericItems.push({ x: it.x + it.w * frac + 20, raw: sm[0], parsed: pSub });
        }
      }
    }

    if (validDates.length === 0) {
      // Ligne sans date : est-ce une ligne suspecte/corrompue qui ressemble à une opération ?
      const looksLikeOp =
        numericItems.length > 0 ||
        /\b(chq|cheque|virement|versement|retrait|frais|commission|prelevement|erreur|illisible|scan|###|\?\?\?)\b/i.test(norm);
      if (looksLikeOp) {
        warnings.push({
          lineNo: ln.lineNo,
          page: ln.page,
          rawText: text,
          reason: 'Ligne contenant un montant ou mot-clé bancaire sans date valide.',
        });
      }
      continue;
    }

    if (numericItems.length === 0) {
      warnings.push({
        lineNo: ln.lineNo,
        page: ln.page,
        rawText: text,
        reason: 'Date détectée mais aucun montant décimal lisible sur cette ligne.',
      });
      continue;
    }

    const date_op = validDates[0].iso;
    const date_valeur = validDates.length >= 2 && validDates[1].index < 30 ? validDates[1].iso : null;

    // Construire le libellé en retirant dates et montants finaux
    let libelle = text;
    for (const d of validDates.slice(0, date_valeur ? 2 : 1)) {
      libelle = libelle.replace(d.raw, ' ');
    }
    for (const ni of numericItems) {
      const idx = libelle.lastIndexOf(ni.raw);
      if (idx >= 0) libelle = libelle.slice(0, idx) + ' ' + libelle.slice(idx + ni.raw.length);
    }
    libelle = libelle.replace(/\s+/g, ' ').trim();

    if (!libelle || libelle.length < 2) {
      warnings.push({
        lineNo: ln.lineNo,
        page: ln.page,
        rawText: text,
        reason: 'Libellé manquant ou tronqué : veuillez vérifier cette opération.',
      });
      libelle = 'Opération à vérifier';
    }

    let debit = 0;
    let credit = 0;
    let solde_ligne = null;
    let directionAmbiguous = false;

    const assignByColumnX = colX.debit !== null && colX.credit !== null;

    if (assignByColumnX) {
      for (const ni of numericItems) {
        const candidates = [
          { col: 'debit', dist: Math.abs(ni.x - colX.debit) },
          { col: 'credit', dist: Math.abs(ni.x - colX.credit) },
        ];
        if (colX.solde !== null) candidates.push({ col: 'solde', dist: Math.abs(ni.x - colX.solde) });
        candidates.sort((a, b) => a.dist - b.dist);
        const best = candidates[0].col;
        if (best === 'debit') debit = Math.abs(ni.parsed.value);
        else if (best === 'credit') credit = Math.abs(ni.parsed.value);
        else if (best === 'solde') solde_ligne = ni.parsed.value;
      }
    } else {
      // Sans en-têtes X explicites : si >= 2 nombres, le dernier est souvent le solde courant
      let amtItem = numericItems[0];
      if (numericItems.length >= 2) {
        solde_ligne = numericItems[numericItems.length - 1].parsed.value;
        amtItem = numericItems[numericItems.length - 2];
      }
      const val = amtItem.parsed.value;
      const hint = amtItem.parsed.dcHint;

      if (hint === 'C') credit = Math.abs(val);
      else if (hint === 'D') debit = Math.abs(val);
      else if (val < 0) debit = Math.abs(val);
      else if (prevRunningBalance !== null && solde_ligne !== null) {
        const delta = Math.round((solde_ligne - prevRunningBalance) * 100) / 100;
        if (Math.abs(delta - Math.abs(val)) < 0.05) credit = Math.abs(val);
        else if (Math.abs(delta + Math.abs(val)) < 0.05) debit = Math.abs(val);
        else if (isCreditByKeyword(libelle)) credit = Math.abs(val);
        else if (isDebitByKeyword(libelle)) debit = Math.abs(val);
        else {
          debit = Math.abs(val);
          directionAmbiguous = true;
        }
      } else if (isCreditByKeyword(libelle)) {
        credit = Math.abs(val);
      } else if (isDebitByKeyword(libelle)) {
        debit = Math.abs(val);
      } else {
        debit = Math.abs(val);
        directionAmbiguous = true;
      }
    }

    if (solde_ligne !== null) prevRunningBalance = solde_ligne;

    if (directionAmbiguous) {
      warnings.push({
        lineNo: ln.lineNo,
        page: ln.page,
        rawText: text,
        reason: 'Sens Débit/Crédit déduit automatiquement (colonnes non détectées) : à confirmer.',
      });
    }

    const type_op = detectTypeOp(libelle, debit, credit);
    const cheque_numero = extractChequeNumero(libelle, '');

    operations.push({
      lineNo: ln.lineNo,
      date_op,
      date_valeur,
      libelle,
      reference: '',
      cheque_numero,
      type_op,
      categorie: '',
      debit: Math.round(debit * 100) / 100,
      credit: Math.round(credit * 100) / 100,
      solde_ligne,
      notes: '',
    });
  }

  if (solde_releve_extrait === null && operations.length > 0) {
    const withBal = operations.filter((o) => o.solde_ligne !== null);
    if (withBal.length) {
      solde_releve_extrait = withBal[withBal.length - 1].solde_ligne;
      solde_releve_date = withBal[withBal.length - 1].date_op;
    }
  }

  return {
    fileType: 'pdf',
    pages: numPages,
    rows: operations,
    warnings,
    solde_releve_extrait,
    solde_releve_date,
    total_rows: operations.length + warnings.length,
  };
}

// ---------- Parseur Excel (.xlsx) & CSV avec mappage auto + manuel ----------
function parseCsvText(buffer) {
  let text = buffer.toString('utf8');
  if (text.includes('\uFFFD')) text = buffer.toString('latin1');
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);

  const sampleLines = text.split(/\r?\n/).filter((l) => l.trim()).slice(0, 10);
  const candidates = [';', ',', '\t'];
  let sep = ';';
  let bestScore = -1;
  for (const c of candidates) {
    const counts = sampleLines.map((l) => l.split(c).length - 1);
    const total = counts.reduce((a, b) => a + b, 0);
    if (total > bestScore) {
      bestScore = total;
      sep = c;
    }
  }

  const rows = [];
  let row = [];
  let cur = '';
  let inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"' && text[i + 1] === '"') {
        cur += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        cur += ch;
      }
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === sep) {
      row.push(cur.trim());
      cur = '';
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(cur.trim());
      if (row.some((cell) => cell !== '')) rows.push(row);
      row = [];
      cur = '';
    } else {
      cur += ch;
    }
  }
  if (cur.length || row.length) {
    row.push(cur.trim());
    if (row.some((cell) => cell !== '')) rows.push(row);
  }
  return rows;
}

function cellToPlain(val) {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) return val;
  if (typeof val === 'object') {
    if (val.result !== undefined) return cellToPlain(val.result);
    if (val.richText) return val.richText.map((r) => r.text).join('');
    if (val.text !== undefined) return String(val.text);
    if (val.hyperlink) return String(val.text || val.hyperlink);
    return String(val);
  }
  return val;
}

const OP_HEADER_RULES = {
  date_op: [/^date\s*(?:d'?)?(?:op\.?|operation|compta|ecriture|mvt|mouvement)?\.?$/i, /^date$/i, /^jour/i, /\bdate\b(?!.*valeur)/i],
  date_valeur: [/date\s*valeur/i, /^valeur$/i],
  libelle: [/libell|design|descript|motif|intitul|operation|detail/i],
  reference: [/ref|piece|n[°o]\s*piece|justif/i],
  cheque_numero: [/n[°o]?\s*ch[eèé]q|ch[eèé]que|num.*ch/i],
  type_op: [/type|nature|mode|moyen/i],
  categorie: [/categ|poste|compte\s+compt|rubrique/i],
  debit: [/d[eé]bit|sortie|depense|retrait|decaissement/i],
  credit: [/cr[eé]dit|entree|recette|versement|encaissement/i],
  montant: [/montant|somme|valeur\s*da|amount/i],
  solde_ligne: [/solde|balance/i],
};

const CHQ_HEADER_RULES = {
  numero: [/num|n[°o]\s*ch|ch[eèé]que|serial/i],
  banque_emettrice: [/banque|etablissement|domicil/i],
  sens: [/sens|direction|type\s*\(emis/i],
  beneficiaire: [/benef|tiers|fournisseur|client|ordre|nom/i],
  objet: [/objet|motif|libell|facture|detail/i],
  montant: [/montant|somme|valeur|amount/i],
  date_emission: [/emission|emis|date\s*ch|date$/i],
  date_echeance: [/echeance|ech[eé]|exigib|due/i],
  statut: [/statut|etat|status/i],
  notes: [/note|observ|comment/i],
};

function detectHeaderRow(grid, target) {
  const rules = target === 'cheques' ? CHQ_HEADER_RULES : OP_HEADER_RULES;
  const allRegexes = Object.values(rules).flat();
  let bestIdx = 0;
  let bestScore = -1;
  const limit = Math.min(20, grid.length);
  for (let i = 0; i < limit; i++) {
    const row = grid[i] || [];
    let score = 0;
    for (const cell of row) {
      const s = stripAccents(String(cell || '')).trim();
      if (!s || s.length > 45) continue;
      if (allRegexes.some((re) => re.test(s))) score += 2;
    }
    if (score > bestScore) {
      bestScore = score;
      bestIdx = i;
    }
  }
  return bestScore > 0 ? bestIdx : 0;
}

function autoMapColumns(headers, target) {
  const rules = target === 'cheques' ? CHQ_HEADER_RULES : OP_HEADER_RULES;
  const mapping = {};
  const usedCols = new Set();

  for (const [field, regexes] of Object.entries(rules)) {
    for (const re of regexes) {
      const idx = headers.findIndex((h, i) => !usedCols.has(i) && re.test(stripAccents(String(h || '')).trim()));
      if (idx >= 0) {
        mapping[field] = idx;
        usedCols.add(idx);
        break;
      }
    }
  }
  return mapping;
}

async function parseSpreadsheet(buffer, filename, opts = {}) {
  const target = opts.target === 'cheques' ? 'cheques' : 'operations';
  const ext = path.extname(filename || '').toLowerCase();
  let sheets = ['Feuille 1'];
  let activeSheet = 'Feuille 1';
  let grid = [];

  if (ext === '.csv' || ext === '.txt') {
    grid = parseCsvText(buffer);
  } else {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buffer);
    sheets = wb.worksheets.map((ws) => ws.name);
    const ws = opts.sheetName && wb.getWorksheet(opts.sheetName)
      ? wb.getWorksheet(opts.sheetName)
      : wb.worksheets.find((w) => w.rowCount > 0) || wb.worksheets[0];
    if (!ws) throw new Error('Le classeur Excel ne contient aucune feuille exploitable.');
    activeSheet = ws.name;
    ws.eachRow({ includeEmpty: false }, (row) => {
      const arr = [];
      const maxCol = Math.max(row.cellCount, row.actualCellCount, 1);
      for (let c = 1; c <= maxCol; c++) {
        arr.push(cellToPlain(row.getCell(c).value));
      }
      if (arr.some((v) => String(v ?? '').trim() !== '')) grid.push(arr);
    });
  }

  if (!grid.length) {
    return {
      fileType: ext === '.csv' ? 'csv' : 'xlsx',
      sheets,
      activeSheet,
      headerRowIndex: 0,
      headers: [],
      mapping: {},
      rows: [],
      warnings: [{ lineNo: 1, rawText: '', reason: 'Fichier vide ou aucune donnée détectée.' }],
      solde_releve_extrait: null,
      solde_releve_date: null,
      total_rows: 0,
    };
  }

  const headerRowIndex =
    Number.isInteger(opts.headerRowIndex) && opts.headerRowIndex >= 0 && opts.headerRowIndex < grid.length
      ? opts.headerRowIndex
      : detectHeaderRow(grid, target);

  const rawHeaders = grid[headerRowIndex] || [];
  const maxWidth = Math.max(rawHeaders.length, ...grid.slice(headerRowIndex, headerRowIndex + 30).map((r) => r.length));
  const headers = Array.from({ length: maxWidth }, (_, i) => {
    const h = String(rawHeaders[i] ?? '').trim();
    return h || `Colonne ${i + 1}`;
  });

  const autoMap = autoMapColumns(headers, target);
  const mapping = opts.mapping && typeof opts.mapping === 'object' ? { ...opts.mapping } : autoMap;
  // Normaliser les valeurs de mapping (entiers ou null)
  for (const k of Object.keys(mapping)) {
    const v = mapping[k];
    if (v === '' || v === null || v === undefined || Number.isNaN(Number(v))) delete mapping[k];
    else mapping[k] = Number(v);
  }

  const rows = [];
  const warnings = [];
  let solde_releve_extrait = null;
  let solde_releve_date = null;

  for (let i = headerRowIndex + 1; i < grid.length; i++) {
    const r = grid[i] || [];
    const lineNo = i + 1;
    const rawText = r.map((x) => (x instanceof Date ? parseLocalDate(x) : String(x ?? ''))).join(' | ').trim();
    if (!rawText || rawText.replace(/\|/g, '').trim() === '') continue;

    // Ignorer les lignes Total / Solde final mais capter le solde relevé si présent
    const firstCellNorm = stripAccents(String(r[0] ?? '')).toLowerCase();
    if (/^(total|totaux|sous-total|nouveau\s+solde|solde\s+final)/i.test(firstCellNorm)) {
      if (/solde/i.test(firstCellNorm)) {
        const nums = r.map((c) => parseLocalNumber(c)).filter(Boolean);
        if (nums.length) solde_releve_extrait = nums[nums.length - 1].value;
      }
      continue;
    }

    const getVal = (field) => (mapping[field] !== undefined ? r[mapping[field]] : '');

    if (target === 'operations') {
      const dateRaw = getVal('date_op');
      const date_op = parseLocalDate(dateRaw);
      const date_valeur = parseLocalDate(getVal('date_valeur'));
      const libelle = String(getVal('libelle') ?? '').trim();
      const reference = String(getVal('reference') ?? '').trim();
      const chqRaw = String(getVal('cheque_numero') ?? '').trim();
      const categorie = String(getVal('categorie') ?? '').trim();

      const pDebit = parseLocalNumber(getVal('debit'));
      const pCredit = parseLocalNumber(getVal('credit'));
      const pMontant = parseLocalNumber(getVal('montant'));
      const pSolde = parseLocalNumber(getVal('solde_ligne'));

      let debit = pDebit ? Math.abs(pDebit.value) : 0;
      let credit = pCredit ? Math.abs(pCredit.value) : 0;

      if (debit === 0 && credit === 0 && pMontant) {
        if (pMontant.dcHint === 'C') credit = Math.abs(pMontant.value);
        else if (pMontant.dcHint === 'D') debit = Math.abs(pMontant.value);
        else if (pMontant.value < 0) debit = Math.abs(pMontant.value);
        else credit = Math.abs(pMontant.value);
      }

      if (!date_op) {
        warnings.push({ lineNo, rawText, reason: `Date d'opération invalide ou manquante ("${dateRaw ?? ''}").` });
        continue;
      }
      if (debit === 0 && credit === 0) {
        warnings.push({ lineNo, rawText, reason: 'Aucun montant Débit/Crédit valide détecté sur cette ligne.' });
        continue;
      }

      const finalLib = libelle || reference || 'Opération importée';
      const rawType = String(getVal('type_op') ?? '').trim();
      const type_op = TYPES_OP.includes(rawType) ? rawType : detectTypeOp(finalLib, debit, credit);
      const cheque_numero = chqRaw ? chqRaw.replace(/[^\dA-Za-z-]/g, '') : extractChequeNumero(finalLib, reference);
      const solde_ligne = pSolde ? pSolde.value : null;

      if (solde_ligne !== null) {
        solde_releve_extrait = solde_ligne;
        solde_releve_date = date_op;
      }

      rows.push({
        lineNo,
        date_op,
        date_valeur,
        libelle: finalLib,
        reference,
        cheque_numero,
        type_op,
        categorie,
        debit: Math.round(debit * 100) / 100,
        credit: Math.round(credit * 100) / 100,
        solde_ligne,
        notes: '',
      });
    } else {
      // Import de chèques
      const numero = String(getVal('numero') ?? '').trim();
      const beneficiaire = String(getVal('beneficiaire') ?? '').trim();
      const pMontant = parseLocalNumber(getVal('montant'));
      const montant = pMontant ? Math.abs(pMontant.value) : 0;
      const date_emission = parseLocalDate(getVal('date_emission')) || todayIso();
      const date_echeance = parseLocalDate(getVal('date_echeance')) || date_emission;
      const banque_emettrice = String(getVal('banque_emettrice') ?? '').trim();
      const objet = String(getVal('objet') ?? '').trim();
      const notes = String(getVal('notes') ?? '').trim();

      const sensRaw = stripAccents(String(getVal('sens') ?? '')).toLowerCase();
      const sens = /recu|client|entree/.test(sensRaw) ? 'recu' : 'emis';

      const stRaw = stripAccents(String(getVal('statut') ?? '')).toLowerCase();
      let statut = 'emis';
      if (/encaiss|paye/.test(stRaw)) statut = 'encaisse';
      else if (/present/.test(stRaw)) statut = 'presente';
      else if (/rejet|impay/.test(stRaw)) statut = 'rejete';
      else if (/annul/.test(stRaw)) statut = 'annule';

      if (!numero) {
        warnings.push({ lineNo, rawText, reason: 'Numéro de chèque manquant.' });
        continue;
      }
      if (montant <= 0) {
        warnings.push({ lineNo, rawText, reason: 'Montant du chèque invalide ou nul.' });
        continue;
      }

      rows.push({
        lineNo,
        numero,
        banque_emettrice,
        sens,
        beneficiaire: beneficiaire || 'Non renseigné',
        objet,
        montant: Math.round(montant * 100) / 100,
        date_emission,
        date_echeance,
        statut,
        notes,
      });
    }
  }

  return {
    fileType: ext === '.csv' ? 'csv' : 'xlsx',
    sheets,
    activeSheet,
    headerRowIndex,
    headers,
    mapping,
    rows,
    warnings,
    solde_releve_extrait,
    solde_releve_date,
    total_rows: rows.length + warnings.length,
  };
}

// ---------- Calcul des soldes & détection d'écarts ----------
async function getComptesWithStats() {
  const settings = await getAllSettings();
  const seuilEcart = Math.max(0, parseFloat(settings.alerte_ecart_seuil) || 0.01);
  const comptes = await all('SELECT * FROM comptes ORDER BY actif DESC, id ASC');
  const opSums = await all(
    `SELECT compte_id,
            COUNT(*) AS nb_ops,
            COALESCE(SUM(credit), 0) AS total_credit,
            COALESCE(SUM(debit), 0) AS total_debit,
            MAX(date_op) AS last_op_date
     FROM operations
     GROUP BY compte_id`
  );
  const chqPending = await all(
    `SELECT compte_id,
            COUNT(*) AS nb_cheques_attente,
            COALESCE(SUM(CASE WHEN sens = 'emis' THEN montant ELSE 0 END), 0) AS total_emis_attente,
            COALESCE(SUM(CASE WHEN sens = 'recu' THEN montant ELSE 0 END), 0) AS total_recus_attente
     FROM cheques
     WHERE statut IN ('emis', 'presente')
     GROUP BY compte_id`
  );

  const opMap = new Map(opSums.map((r) => [Number(r.compte_id), r]));
  const chqMap = new Map(chqPending.map((r) => [Number(r.compte_id), r]));

  return comptes.map((c) => {
    const o = opMap.get(Number(c.id)) || { nb_ops: 0, total_credit: 0, total_debit: 0, last_op_date: null };
    const q = chqMap.get(Number(c.id)) || { nb_cheques_attente: 0, total_emis_attente: 0, total_recus_attente: 0 };
    const solde_initial = Number(c.solde_initial || 0);
    const total_credit = Number(o.total_credit || 0);
    const total_debit = Number(o.total_debit || 0);
    const solde_calcule = Math.round((solde_initial + total_credit - total_debit) * 100) / 100;
    const solde_releve = c.solde_releve !== null && c.solde_releve !== undefined ? Number(c.solde_releve) : null;
    const ecart = solde_releve !== null ? Math.round((solde_calcule - solde_releve) * 100) / 100 : null;
    const a_ecart = ecart !== null && Math.abs(ecart) > seuilEcart;
    const solde_previsionnel =
      Math.round((solde_calcule + Number(q.total_recus_attente || 0) - Number(q.total_emis_attente || 0)) * 100) / 100;

    return {
      ...c,
      id: Number(c.id),
      solde_initial,
      total_credit,
      total_debit,
      solde_calcule,
      solde_releve,
      ecart,
      a_ecart,
      solde_previsionnel,
      nb_ops: Number(o.nb_ops || 0),
      last_op_date: o.last_op_date || null,
      nb_cheques_attente: Number(q.nb_cheques_attente || 0),
      total_emis_attente: Number(q.total_emis_attente || 0),
      total_recus_attente: Number(q.total_recus_attente || 0),
    };
  });
}

// ---------- Helper historique chèque ----------
async function logChequeHistory(chequeId, ancienStatut, nouveauStatut, motif, source = 'manuel', utilisateur = ADMIN_USER) {
  await run(
    'INSERT INTO cheque_historique(cheque_id, ancien_statut, nouveau_statut, motif, source, utilisateur, created_at) VALUES(?,?,?,?,?,?,?)',
    chequeId,
    ancienStatut || null,
    nouveauStatut,
    String(motif || '').slice(0, 400),
    source,
    utilisateur,
    nowIso()
  );
}

// ---------- Rapprochement chèque <-> opération ----------
async function linkChequeOperation(chequeId, operationId, { markEncaisse = true, source = 'rapprochement', motif = '', user = ADMIN_USER } = {}) {
  const chq = await one('SELECT * FROM cheques WHERE id = ?', chequeId);
  if (!chq) throw new Error('Chèque introuvable.');

  if (!operationId) {
    // Délier
    if (chq.operation_id) {
      await run('UPDATE operations SET rapproche = 0, cheque_id = NULL WHERE id = ?', chq.operation_id);
    }
    await run('UPDATE cheques SET operation_id = NULL, updated_at = ? WHERE id = ?', nowIso(), chequeId);
    await logChequeHistory(chequeId, chq.statut, chq.statut, motif || 'Rapprochement bancaire retiré', source, user);
    return one('SELECT * FROM cheques WHERE id = ?', chequeId);
  }

  const op = await one('SELECT * FROM operations WHERE id = ?', operationId);
  if (!op) throw new Error('Opération bancaire introuvable.');

  // Nettoyer anciens liens éventuels
  if (chq.operation_id && Number(chq.operation_id) !== Number(operationId)) {
    await run('UPDATE operations SET rapproche = 0, cheque_id = NULL WHERE id = ?', chq.operation_id);
  }
  if (op.cheque_id && Number(op.cheque_id) !== Number(chequeId)) {
    await run('UPDATE cheques SET operation_id = NULL WHERE id = ?', op.cheque_id);
  }

  const newStatut = markEncaisse && ['emis', 'presente'].includes(chq.statut) ? 'encaisse' : chq.statut;
  const dateEnc = newStatut === 'encaisse' ? op.date_op : chq.date_encaissement;

  await run(
    'UPDATE cheques SET operation_id = ?, statut = ?, date_encaissement = ?, updated_at = ? WHERE id = ?',
    operationId,
    newStatut,
    dateEnc,
    nowIso(),
    chequeId
  );
  await run('UPDATE operations SET rapproche = 1, cheque_id = ? WHERE id = ?', chequeId, operationId);

  const msg =
    motif ||
    `Rapproché avec l'opération du ${op.date_op} (${op.libelle.slice(0, 60)})`;
  await logChequeHistory(chequeId, chq.statut, newStatut, msg, source, user);

  return one('SELECT * FROM cheques WHERE id = ?', chequeId);
}

// ---------- Exports Excel (.xlsx) & PDF (.pdf) ----------
async function buildExcelWorkbook() {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Suivi Bancaire — Mounir Chellat';
  wb.created = new Date();

  const comptes = await getComptesWithStats();
  const operations = await all(
    `SELECT o.*, c.nom AS compte_nom, c.banque AS compte_banque
     FROM operations o
     LEFT JOIN comptes c ON c.id = o.compte_id
     ORDER BY o.date_op DESC, o.id DESC`
  );
  const cheques = await all(
    `SELECT ch.*, c.nom AS compte_nom
     FROM cheques ch
     LEFT JOIN comptes c ON c.id = ch.compte_id
     ORDER BY ch.date_echeance ASC, ch.id DESC`
  );
  const hist = await all(
    `SELECT h.*, ch.numero AS cheque_numero, ch.beneficiaire
     FROM cheque_historique h
     LEFT JOIN cheques ch ON ch.id = h.cheque_id
     ORDER BY h.created_at DESC, h.id DESC`
  );

  const moneyFmt = '#,##0.00 "DA"';
  const styleHeader = (row) => {
    row.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
    row.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4F46E5' } };
    row.alignment = { vertical: 'middle', horizontal: 'left' };
    row.height = 24;
  };

  // Feuille 1 : Synthèse & Soldes
  const ws1 = wb.addWorksheet('Synthèse & Soldes');
  ws1.columns = [
    { header: 'Compte', key: 'nom', width: 26 },
    { header: 'Banque', key: 'banque', width: 22 },
    { header: 'RIB / N° Compte', key: 'numero_compte', width: 26 },
    { header: 'Solde initial', key: 'solde_initial', width: 18 },
    { header: 'Total Crédits', key: 'total_credit', width: 18 },
    { header: 'Total Débits', key: 'total_debit', width: 18 },
    { header: 'Solde calculé', key: 'solde_calcule', width: 18 },
    { header: 'Solde relevé', key: 'solde_releve', width: 18 },
    { header: 'Écart', key: 'ecart', width: 16 },
    { header: 'Statut écart', key: 'statut_ecart', width: 18 },
    { header: 'Chèques en attente', key: 'nb_cheques_attente', width: 18 },
  ];
  styleHeader(ws1.getRow(1));
  for (const c of comptes) {
    const r = ws1.addRow({
      ...c,
      statut_ecart: c.solde_releve === null ? 'Non vérifié' : c.a_ecart ? 'ÉCART DÉTECTÉ' : 'Conforme',
    });
    for (const col of ['solde_initial', 'total_credit', 'total_debit', 'solde_calcule', 'solde_releve', 'ecart']) {
      if (r.getCell(col).value !== null && r.getCell(col).value !== undefined) {
        r.getCell(col).numFmt = moneyFmt;
      }
    }
    if (c.a_ecart) {
      r.getCell('statut_ecart').font = { bold: true, color: { argb: 'FFDC2626' } };
      r.getCell('ecart').font = { bold: true, color: { argb: 'FFDC2626' } };
    }
  }

  // Feuille 2 : Opérations bancaires
  const ws2 = wb.addWorksheet('Opérations bancaires');
  ws2.columns = [
    { header: 'Date Op.', key: 'date_op', width: 13 },
    { header: 'Date Valeur', key: 'date_valeur', width: 13 },
    { header: 'Compte', key: 'compte_nom', width: 22 },
    { header: 'Type', key: 'type_op', width: 16 },
    { header: 'N° Chèque', key: 'cheque_numero', width: 14 },
    { header: 'Libellé', key: 'libelle', width: 42 },
    { header: 'Débit', key: 'debit', width: 17 },
    { header: 'Crédit', key: 'credit', width: 17 },
    { header: 'Solde relevé', key: 'solde_ligne', width: 17 },
    { header: 'Rapproché', key: 'rapproche_txt', width: 12 },
  ];
  styleHeader(ws2.getRow(1));
  for (const o of operations) {
    const r = ws2.addRow({
      ...o,
      rapproche_txt: o.rapproche ? 'Oui' : 'Non',
    });
    r.getCell('debit').numFmt = moneyFmt;
    r.getCell('credit').numFmt = moneyFmt;
    if (o.solde_ligne !== null && o.solde_ligne !== undefined) r.getCell('solde_ligne').numFmt = moneyFmt;
  }

  // Feuille 3 : Archive Chèques
  const ws3 = wb.addWorksheet('Archive Chèques');
  ws3.columns = [
    { header: 'N° Chèque', key: 'numero', width: 16 },
    { header: 'Sens', key: 'sens_txt', width: 12 },
    { header: 'Banque émettrice', key: 'banque_emettrice', width: 22 },
    { header: 'Compte', key: 'compte_nom', width: 22 },
    { header: 'Bénéficiaire / Émetteur', key: 'beneficiaire', width: 28 },
    { header: 'Objet', key: 'objet', width: 28 },
    { header: 'Montant', key: 'montant', width: 18 },
    { header: "Date d'émission", key: 'date_emission', width: 14 },
    { header: "Date d'échéance", key: 'date_echeance', width: 14 },
    { header: "Date d'encaissement", key: 'date_encaissement', width: 16 },
    { header: 'Statut', key: 'statut_txt', width: 22 },
    { header: 'Scan archivé', key: 'scan_txt', width: 14 },
  ];
  styleHeader(ws3.getRow(1));
  for (const ch of cheques) {
    const r = ws3.addRow({
      ...ch,
      sens_txt: ch.sens === 'recu' ? 'Reçu' : 'Émis',
      statut_txt: STATUT_LABELS[ch.statut] || ch.statut,
      scan_txt: ch.scan_filename ? 'Oui' : 'Non',
    });
    r.getCell('montant').numFmt = moneyFmt;
  }

  // Feuille 4 : Historique Chèques
  const ws4 = wb.addWorksheet('Historique Chèques');
  ws4.columns = [
    { header: 'Date & Heure', key: 'created_at', width: 22 },
    { header: 'N° Chèque', key: 'cheque_numero', width: 16 },
    { header: 'Bénéficiaire', key: 'beneficiaire', width: 26 },
    { header: 'Ancien statut', key: 'ancien_txt', width: 22 },
    { header: 'Nouveau statut', key: 'nouveau_txt', width: 22 },
    { header: 'Source', key: 'source', width: 16 },
    { header: 'Motif / Détail', key: 'motif', width: 44 },
  ];
  styleHeader(ws4.getRow(1));
  for (const h of hist) {
    ws4.addRow({
      ...h,
      created_at: String(h.created_at || '').replace('T', ' ').slice(0, 19),
      ancien_txt: h.ancien_statut ? STATUT_LABELS[h.ancien_statut] || h.ancien_statut : 'Création',
      nouveau_txt: STATUT_LABELS[h.nouveau_statut] || h.nouveau_statut,
    });
  }

  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function buildTemplateWorkbook(kind) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(kind === 'cheques' ? 'Chèques' : 'Opérations');
  if (kind === 'cheques') {
    ws.columns = [
      { header: 'Numéro Chèque', key: 'numero', width: 18 },
      { header: 'Banque émettrice', key: 'banque_emettrice', width: 22 },
      { header: 'Sens', key: 'sens', width: 12 },
      { header: 'Bénéficiaire', key: 'beneficiaire', width: 28 },
      { header: 'Objet', key: 'objet', width: 28 },
      { header: 'Montant', key: 'montant', width: 16 },
      { header: "Date d'émission", key: 'date_emission', width: 16 },
      { header: "Date d'échéance", key: 'date_echeance', width: 16 },
      { header: 'Statut', key: 'statut', width: 16 },
    ];
    ws.addRow({
      numero: '458901',
      banque_emettrice: 'BNA',
      sens: 'Émis',
      beneficiaire: 'Fournisseur Exemple',
      objet: 'Règlement facture F-2026-01',
      montant: 185000,
      date_emission: '10/12/2026',
      date_echeance: '20/12/2026',
      statut: 'Émis',
    });
  } else {
    ws.columns = [
      { header: 'Date opération', key: 'date_op', width: 16 },
      { header: 'Date valeur', key: 'date_valeur', width: 16 },
      { header: 'Libellé', key: 'libelle', width: 40 },
      { header: 'Référence', key: 'reference', width: 16 },
      { header: 'N° Chèque', key: 'cheque_numero', width: 14 },
      { header: 'Débit', key: 'debit', width: 16 },
      { header: 'Crédit', key: 'credit', width: 16 },
      { header: 'Solde', key: 'solde_ligne', width: 18 },
    ];
    ws.addRow({
      date_op: '10/12/2026',
      date_valeur: '10/12/2026',
      libelle: 'PAIEMENT CHEQUE N 458901 FOURNISSEUR EXEMPLE',
      reference: 'OP-001',
      cheque_numero: '458901',
      debit: 185000,
      credit: 0,
      solde_ligne: 1315000,
    });
  }
  ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
  ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4F46E5' } };
  return Buffer.from(await wb.xlsx.writeBuffer());
}

async function buildPdfReport() {
  const settings = await getAllSettings();
  const comptes = await getComptesWithStats();
  const cheques = await all(
    `SELECT ch.*, c.nom AS compte_nom
     FROM cheques ch
     LEFT JOIN comptes c ON c.id = ch.compte_id
     ORDER BY CASE WHEN ch.statut IN ('emis','presente') THEN 0 ELSE 1 END, ch.date_echeance ASC`
  );
  const ops = await all(
    `SELECT o.*, c.nom AS compte_nom
     FROM operations o
     LEFT JOIN comptes c ON c.id = o.compte_id
     ORDER BY o.date_op DESC, o.id DESC
     LIMIT 35`
  );

  const totalSolde = comptes.reduce((s, c) => s + c.solde_calcule, 0);
  const chqAttente = cheques.filter((c) => ['emis', 'presente'].includes(c.statut));
  const totalAttente = chqAttente.reduce((s, c) => s + Number(c.montant || 0), 0);
  const ecarts = comptes.filter((c) => c.a_ecart);
  const alertDays = Math.max(1, parseInt(settings.alerte_echeance_jours, 10) || 7);
  const horizon = new Date(Date.now() + alertDays * 864e5).toISOString().slice(0, 10);
  const echeancesProches = chqAttente.filter((c) => c.date_echeance && c.date_echeance <= horizon);

  const chunks = [];
  const doc = new PDFDocument({ size: 'A4', margin: 40, bufferPages: true });
  doc.on('data', (c) => chunks.push(c));
  const done = new Promise((resolve) => doc.on('end', () => resolve(Buffer.concat(chunks))));

  const W = doc.page.width - 80;
  const INDIGO = '#4f46e5';
  const DARK = '#0f172a';
  const MUTED = '#64748b';
  const BORDER = '#e2e8f0';
  const OK = '#059669';
  const ERR = '#dc2626';
  const WARN = '#d97706';

  const ensureSpace = (needed = 60) => {
    if (doc.y + needed > doc.page.height - 55) {
      doc.addPage();
    }
  };

  // En-tête
  doc.rect(0, 0, doc.page.width, 82).fill('#0f172a');
  doc.fillColor('#ffffff').font('Helvetica-Bold').fontSize(18).text('SUIVI BANCAIRE & ARCHIVE DES CHÈQUES', 40, 22);
  doc
    .fillColor('#cbd5e1')
    .font('Helvetica')
    .fontSize(9.5)
    .text(`Rapport de synthèse financière  •  Édité le ${new Date().toLocaleDateString('fr-FR')}  •  Réalisé par Mounir Chellat`, 40, 48);

  doc.y = 100;

  // Cartes KPI
  const cardW = (W - 24) / 4;
  const kpis = [
    { label: 'SOLDE ACTUEL TOTAL', val: fmtMoney(totalSolde), sub: `${comptes.length} compte(s)`, color: INDIGO },
    { label: 'CHÈQUES EN ATTENTE', val: fmtMoney(totalAttente), sub: `${chqAttente.length} chèque(s)`, color: WARN },
    { label: `ÉCHÉANCES (${alertDays}J)`, val: `${echeancesProches.length} chèque(s)`, sub: fmtMoney(echeancesProches.reduce((s, c) => s + Number(c.montant || 0), 0)), color: INDIGO },
    { label: 'ÉCARTS DE SOLDE', val: ecarts.length ? `${ecarts.length} alerte(s)` : 'Conforme', sub: ecarts.length ? 'Vérification requise' : 'Soldes alignés', color: ecarts.length ? ERR : OK },
  ];

  const kpiY = doc.y;
  kpis.forEach((k, idx) => {
    const x = 40 + idx * (cardW + 8);
    doc.roundedRect(x, kpiY, cardW, 62, 6).fillAndStroke('#f8fafc', BORDER);
    doc.rect(x, kpiY, cardW, 3).fill(k.color);
    doc.fillColor(MUTED).font('Helvetica-Bold').fontSize(7).text(k.label, x + 8, kpiY + 10, { width: cardW - 16 });
    doc.fillColor(DARK).font('Helvetica-Bold').fontSize(11).text(k.val, x + 8, kpiY + 24, { width: cardW - 16 });
    doc.fillColor(MUTED).font('Helvetica').fontSize(7.5).text(k.sub, x + 8, kpiY + 44, { width: cardW - 16 });
  });
  doc.y = kpiY + 76;

  // Bannière d'alerte écarts si présente
  if (ecarts.length) {
    ensureSpace(50 + ecarts.length * 16);
    const boxY = doc.y;
    const boxH = 26 + ecarts.length * 16;
    doc.roundedRect(40, boxY, W, boxH, 6).fillAndStroke('#fef2f2', '#fecaca');
    doc.fillColor(ERR).font('Helvetica-Bold').fontSize(9.5).text('ALERTE — ÉCART DÉTECTÉ ENTRE SOLDE CALCULÉ ET SOLDE DU RELEVÉ BANCAIRE', 50, boxY + 8);
    let ey = boxY + 24;
    for (const c of ecarts) {
      doc
        .fillColor('#7f1d1d')
        .font('Helvetica')
        .fontSize(8.5)
        .text(
          `• ${c.nom} (${c.banque}) : Calculé ${fmtMoney(c.solde_calcule)} vs Relevé ${fmtMoney(c.solde_releve)}  —  Écart : ${fmtMoney(c.ecart)}`,
          52,
          ey
        );
      ey += 15;
    }
    doc.y = boxY + boxH + 14;
  }

  // Helper tableau PDF
  const drawTable = (title, cols, rowsData) => {
    ensureSpace(65);
    doc.fillColor(DARK).font('Helvetica-Bold').fontSize(11.5).text(title, 40, doc.y);
    doc.moveDown(0.35);

    const drawHeader = () => {
      const y = doc.y;
      doc.rect(40, y, W, 20).fill(INDIGO);
      let cx = 44;
      doc.fillColor('#ffffff').font('Helvetica-Bold').fontSize(8);
      for (const col of cols) {
        doc.text(col.label, cx, y + 6, { width: col.w - 6, align: col.align || 'left', lineBreak: false });
        cx += col.w;
      }
      doc.y = y + 20;
    };

    drawHeader();

    if (!rowsData.length) {
      doc.rect(40, doc.y, W, 22).stroke(BORDER);
      doc.fillColor(MUTED).font('Helvetica').fontSize(8.5).text('Aucune donnée enregistrée.', 48, doc.y + 6);
      doc.y += 30;
      return;
    }

    rowsData.forEach((row, rIdx) => {
      if (doc.y + 20 > doc.page.height - 55) {
        doc.addPage();
        drawHeader();
      }
      const y = doc.y;
      if (rIdx % 2 === 1) doc.rect(40, y, W, 19).fill('#f8fafc');
      doc.moveTo(40, y + 19).lineTo(40 + W, y + 19).strokeColor(BORDER).lineWidth(0.5).stroke();
      let cx = 44;
      for (const col of cols) {
        const val = String(row[col.key] ?? '');
        doc
          .fillColor(row._color && col.key === row._colorKey ? row._color : DARK)
          .font(col.bold ? 'Helvetica-Bold' : 'Helvetica')
          .fontSize(7.8)
          .text(val, cx, y + 6, { width: col.w - 6, height: 12, ellipsis: true, align: col.align || 'left', lineBreak: false });
        cx += col.w;
      }
      doc.y = y + 19;
    });
    doc.y += 14;
  };

  // Tableau 1 : Comptes bancaires
  drawTable(
    '1. Situation des comptes bancaires',
    [
      { label: 'Compte', key: 'nom', w: 120, bold: true },
      { label: 'Banque', key: 'banque', w: 80 },
      { label: 'Solde calculé', key: 'sc', w: 92, align: 'right' },
      { label: 'Solde relevé', key: 'sr', w: 92, align: 'right' },
      { label: 'Écart', key: 'ec', w: 78, align: 'right', bold: true },
      { label: 'État', key: 'st', w: 53, align: 'center' },
    ],
    comptes.map((c) => ({
      nom: c.nom,
      banque: c.banque,
      sc: fmtMoney(c.solde_calcule),
      sr: c.solde_releve !== null ? fmtMoney(c.solde_releve) : '—',
      ec: c.ecart !== null ? fmtMoney(c.ecart) : '—',
      st: c.solde_releve === null ? 'N/D' : c.a_ecart ? 'ÉCART' : 'OK',
      _color: c.a_ecart ? ERR : OK,
      _colorKey: 'st',
    }))
  );

  // Tableau 2 : Suivi des chèques
  drawTable(
    '2. Archive et suivi des chèques',
    [
      { label: 'N° Chèque', key: 'numero', w: 68, bold: true },
      { label: 'Sens', key: 'sens', w: 38 },
      { label: 'Bénéficiaire / Tiers', key: 'benef', w: 128 },
      { label: 'Banque', key: 'banque', w: 65 },
      { label: 'Échéance', key: 'ech', w: 62 },
      { label: 'Montant', key: 'mnt', w: 82, align: 'right', bold: true },
      { label: 'Statut', key: 'st', w: 72, align: 'center' },
    ],
    cheques.slice(0, 40).map((ch) => ({
      numero: ch.numero,
      sens: ch.sens === 'recu' ? 'Reçu' : 'Émis',
      benef: ch.beneficiaire,
      banque: ch.banque_emettrice || ch.compte_nom || '—',
      ech: ch.date_echeance || '—',
      mnt: fmtMoney(ch.montant),
      st: ch.statut === 'presente' ? 'Présenté' : (STATUT_LABELS[ch.statut] || ch.statut),
      _color: ch.statut === 'rejete' ? ERR : ch.statut === 'encaisse' ? OK : WARN,
      _colorKey: 'st',
    }))
  );

  // Tableau 3 : Dernières opérations
  drawTable(
    '3. Dernières opérations bancaires',
    [
      { label: 'Date', key: 'date_op', w: 60 },
      { label: 'Compte', key: 'compte', w: 85 },
      { label: 'Type', key: 'type', w: 65 },
      { label: 'Libellé', key: 'libelle', w: 155, max: 36 },
      { label: 'Débit', key: 'debit', w: 75, align: 'right' },
      { label: 'Crédit', key: 'credit', w: 75, align: 'right' },
    ],
    ops.map((o) => ({
      date_op: o.date_op,
      compte: o.compte_nom || '—',
      type: o.type_op,
      libelle: o.libelle,
      debit: o.debit > 0 ? fmtMoney(o.debit) : '—',
      credit: o.credit > 0 ? fmtMoney(o.credit) : '—',
    }))
  );

  // Numéros de page et pied de page
  const range = doc.bufferedPageRange();
  for (let i = 0; i < range.count; i++) {
    doc.switchToPage(i);
    doc
      .fillColor(MUTED)
      .font('Helvetica')
      .fontSize(8)
      .text(
        `Suivi Bancaire — Réalisé par Mounir Chellat   •   Page ${i + 1} / ${range.count}`,
        40,
        doc.page.height - 32,
        { width: W, align: 'center' }
      );
  }

  doc.end();
  return done;
}

// ---------- Données d'exemple 100% fictives (chargées uniquement à la demande) ----------
async function seedDemoData() {
  const existing = await one('SELECT COUNT(*) AS n FROM comptes');
  if (Number(existing?.n || 0) > 0) {
    throw new Error('Des données existent déjà. Effacez-les d’abord si vous souhaitez recharger l’exemple.');
  }

  const c1 = (
    await run(
      'INSERT INTO comptes(nom, banque, numero_compte, agence, devise, solde_initial, solde_releve, solde_releve_date) VALUES(?,?,?,?,?,?,?,?)',
      'Compte Courant Principal',
      'BNA',
      '001 00625 0300 112233 45',
      'Agence Didouche 625',
      'DZD',
      1850000,
      2215500,
      '2026-12-10'
    )
  ).lastInsertRowid;

  const c2 = (
    await run(
      'INSERT INTO comptes(nom, banque, numero_compte, agence, devise, solde_initial, solde_releve, solde_releve_date) VALUES(?,?,?,?,?,?,?,?)',
      'Compte Exploitation',
      'AGB',
      '032 00018 0200 884411 19',
      'Agence Centre 018',
      'DZD',
      920000,
      795000, // Écart volontaire de 15 000 DA pour démonstration de l'alerte d'écart
      '2026-12-11'
    )
  ).lastInsertRowid;

  const c3 = (
    await run(
      'INSERT INTO comptes(nom, banque, numero_compte, agence, devise, solde_initial, solde_releve, solde_releve_date) VALUES(?,?,?,?,?,?,?,?)',
      'Compte Réserve Pro',
      'CPA',
      '004 00142 4010 556677 88',
      'Agence Centrale 142',
      'DZD',
      640000,
      740000,
      '2026-12-08'
    )
  ).lastInsertRowid;

  const demoOps = [
    [c1, '2026-11-18', 'VIREMENT CLIENT ATLAS DISTRIBUTION', 'VIR-101', '', 'Virement', 'Ventes', 0, 620000, 2470000],
    [c1, '2026-11-22', 'PAIEMENT CHEQUE N 501201 FOURNISSEUR EL AMEL', 'CHQ-501201', '501201', 'Chèque', 'Achats', 185000, 0, 2285000],
    [c1, '2026-11-28', 'PRELEVEMENT SONELGAZ FACTURE T4', 'PRLV-88', '', 'Prélèvement', 'Énergie', 24500, 0, 2260500],
    [c1, '2026-12-02', 'COMMISSION TENUE DE COMPTE NOVEMBRE', 'FRS-11', '', 'Frais bancaires', 'Frais', 3500, 0, 2257000],
    [c1, '2026-12-05', 'REMISE CHEQUE N 784510 CLIENT DJURDJURA LOGISTIQUE', 'REM-784510', '784510', 'Chèque', 'Ventes', 0, 310000, 2567000],
    [c1, '2026-12-09', 'PAIEMENT CHEQUE N 501202 IMPRIMERIE MEDITERRANEE', 'CHQ-501202', '501202', 'Chèque', 'Fournitures', 351500, 0, 2215500],
    [c2, '2026-11-20', 'VERSEMENT ESPECES CAISSE SEMAINE 47', 'VERS-47', '', 'Versement', 'Recettes', 0, 240000, 1160000],
    [c2, '2026-11-26', 'PAIEMENT CHEQUE N 330811 TRANSPORT KABILIA', 'CHQ-330811', '330811', 'Chèque', 'Transport', 145000, 0, 1015000],
    [c2, '2026-12-03', 'VIREMENT LOYER ENTREPOT DECEMBRE', 'VIR-LOY', '', 'Virement', 'Loyer', 180000, 0, 835000],
    [c2, '2026-12-08', 'RETRAIT ESPECES PETITE CAISSE', 'RET-09', '', 'Retrait', 'Caisse', 25000, 0, 810000],
    [c3, '2026-12-04', 'VIREMENT INTERNE APPROVISIONNEMENT RESERVE', 'VIR-RES', '', 'Virement', 'Trésorerie', 0, 100000, 740000],
  ];

  const opIds = {};
  for (const [cid, dt, lib, ref, chq, typ, cat, deb, cred, sol] of demoOps) {
    const hash = makeDedupeHash(cid, dt, deb, cred, lib);
    const ins = await run(
      'INSERT INTO operations(compte_id, date_op, date_valeur, libelle, reference, cheque_numero, type_op, categorie, debit, credit, solde_ligne, dedupe_hash) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)',
      cid, dt, dt, lib, ref, chq, typ, cat, deb, cred, sol, hash
    );
    if (chq) opIds[chq] = ins.lastInsertRowid;
  }

  const today = new Date();
  const addDays = (d) => new Date(today.getTime() + d * 864e5).toISOString().slice(0, 10);

  const demoCheques = [
    {
      numero: '501201', compte_id: c1, banque: 'BNA', sens: 'emis', benef: 'Fournisseur El Amel',
      objet: 'Facture marchandises F-2026-118', montant: 185000, em: '2026-11-15', ech: '2026-11-22',
      statut: 'encaisse', opId: opIds['501201'], enc: '2026-11-22',
      hist: [
        ['emis', 'Création du chèque fournisseur'],
        ['presente', 'Déposé par le bénéficiaire'],
        ['encaisse', 'Rapproché avec le relevé BNA du 22/11/2026'],
      ],
    },
    {
      numero: '501202', compte_id: c1, banque: 'BNA', sens: 'emis', benef: 'Imprimerie Méditerranée',
      objet: 'Impression packagings', montant: 351500, em: '2026-12-01', ech: '2026-12-09',
      statut: 'encaisse', opId: opIds['501202'], enc: '2026-12-09',
      hist: [
        ['emis', 'Chèque remis à la livraison'],
        ['encaisse', 'Débit constaté sur le relevé BNA'],
      ],
    },
    {
      numero: '501203', compte_id: c1, banque: 'BNA', sens: 'emis', benef: 'Distributeur Nord Équipement',
      objet: 'Acompte matériel informatique', montant: 240000, em: addDays(-6), ech: addDays(3),
      statut: 'presente', opId: null, enc: null,
      hist: [
        ['emis', 'Émission chèque acompte 50%'],
        ['presente', 'Présenté en banque — en attente de compensation'],
      ],
    },
    {
      numero: '501204', compte_id: c1, banque: 'BNA', sens: 'emis', benef: 'Maintenance Industrielle DZ',
      objet: 'Contrat annuel révision', montant: 115000, em: addDays(-3), ech: addDays(5),
      statut: 'emis', opId: null, enc: null,
      hist: [['emis', 'Chèque émis et archivé']],
    },
    {
      numero: '784510', compte_id: c1, banque: 'BEA', sens: 'recu', benef: 'Client Djurdjura Logistique',
      objet: 'Règlement facture C-2026-441', montant: 310000, em: '2026-12-02', ech: '2026-12-05',
      statut: 'encaisse', opId: opIds['784510'], enc: '2026-12-05',
      hist: [
        ['emis', 'Chèque reçu du client'],
        ['presente', 'Remis à l’encaissement agence BNA'],
        ['encaisse', 'Crédité sur le relevé BNA du 05/12/2026'],
      ],
    },
    {
      numero: '912044', compte_id: c2, banque: 'CPA', sens: 'recu', benef: 'Client Horizons Services',
      objet: 'Solde commande #892', montant: 425000, em: addDays(-5), ech: addDays(2),
      statut: 'presente', opId: null, enc: null,
      hist: [
        ['emis', 'Chèque client réceptionné'],
        ['presente', 'Remis à l’encaissement AGB'],
      ],
    },
    {
      numero: '330812', compte_id: c2, banque: 'AGB', sens: 'emis', benef: 'Société Logistique Sud',
      objet: 'Fret marchandises novembre', montant: 98000, em: addDays(-12), ech: addDays(-2),
      statut: 'rejete', opId: null, enc: null,
      hist: [
        ['emis', 'Émission chèque fret'],
        ['presente', 'Présentation en chambre de compensation'],
        ['rejete', 'Rejet technique : signature non conforme — à réémettre'],
      ],
    },
  ];

  for (const ch of demoCheques) {
    const ins = await run(
      'INSERT INTO cheques(numero, compte_id, banque_emettrice, sens, beneficiaire, objet, montant, date_emission, date_echeance, date_encaissement, statut, operation_id) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)',
      ch.numero, ch.compte_id, ch.banque, ch.sens, ch.benef, ch.objet, ch.montant, ch.em, ch.ech, ch.enc, ch.statut, ch.opId
    );
    const chId = ins.lastInsertRowid;
    if (ch.opId) {
      await run('UPDATE operations SET rapproche = 1, cheque_id = ? WHERE id = ?', chId, ch.opId);
    }
    let prev = null;
    for (const [st, motif] of ch.hist) {
      await logChequeHistory(chId, prev, st, motif, 'manuel', 'demo');
      prev = st;
    }
  }

  return { ok: true, comptes: 3, operations: demoOps.length, cheques: demoCheques.length };
}

async function clearAllData() {
  await run('DELETE FROM cheque_historique');
  await run('DELETE FROM cheques');
  await run('DELETE FROM operations');
  await run('DELETE FROM imports');
  await run('DELETE FROM comptes');
  try {
    for (const f of fs.readdirSync(uploadsDir)) {
      fs.unlinkSync(path.join(uploadsDir, f));
    }
  } catch {}
  return { ok: true };
}

// ---------- Utilitaires HTTP ----------
const MAX_BODY = 30 * 1024 * 1024; // 30 Mo (pour PDF / Excel / Scans)

const readBodyBuffer = (req) =>
  new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', (c) => {
      size += c.length;
      if (size > MAX_BODY) {
        reject(new Error('Fichier trop volumineux (limite 30 Mo).'));
        req.destroy();
        return;
      }
      chunks.push(c);
    });
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });

const readJson = async (req) => {
  const buf = await readBodyBuffer(req);
  if (!buf.length) return {};
  try {
    return JSON.parse(buf.toString('utf8'));
  } catch {
    throw new Error('Corps JSON invalide.');
  }
};

const sendJson = (res, code, data) => {
  const body = JSON.stringify(data);
  res.writeHead(code, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
  });
  res.end(body);
};

const sendHtml = (res, code, html) => {
  res.writeHead(code, {
    'Content-Type': 'text/html; charset=utf-8',
    'Cache-Control': 'no-store',
  });
  res.end(html);
};

// Parseur multipart/form-data simple (sans dépendance externe)
function parseMultipart(buffer, contentType) {
  const m = contentType.match(/boundary=(?:"([^"]+)"|([^\s;]+))/i);
  if (!m) throw new Error('Boundary multipart manquant.');
  const boundary = Buffer.from('--' + (m[1] || m[2]));
  const fields = {};
  let file = null;

  let pos = buffer.indexOf(boundary);
  while (pos >= 0) {
    pos += boundary.length;
    if (buffer[pos] === 45 && buffer[pos + 1] === 45) break; // --
    if (buffer[pos] === 13 && buffer[pos + 1] === 10) pos += 2;
    const next = buffer.indexOf(boundary, pos);
    if (next < 0) break;
    const part = buffer.subarray(pos, next - 2); // retirer CRLF final
    const headerEnd = part.indexOf(Buffer.from('\r\n\r\n'));
    if (headerEnd >= 0) {
      const head = part.subarray(0, headerEnd).toString('utf8');
      const body = part.subarray(headerEnd + 4);
      const nameMatch = head.match(/name="([^"]+)"/i);
      const fileMatch = head.match(/filename="([^"]*)"/i);
      const mimeMatch = head.match(/content-type:\s*([^\r\n]+)/i);
      if (fileMatch && fileMatch[1]) {
        file = {
          field: nameMatch ? nameMatch[1] : 'file',
          filename: path.basename(fileMatch[1]),
          mime: mimeMatch ? mimeMatch[1].trim() : 'application/octet-stream',
          buffer: body,
        };
      } else if (nameMatch) {
        fields[nameMatch[1]] = body.toString('utf8');
      }
    }
    pos = next;
  }
  return { fields, file };
}

// ---------- Serveur HTTP ----------
const server = http.createServer(async (req, res) => {
  const urlObj = new URL(req.url || '/', `http://${req.headers.host || 'localhost'}`);
  const p = urlObj.pathname;
  const q = urlObj.searchParams;
  const method = req.method || 'GET';

  try {
    // Healthcheck public
    if (method === 'GET' && p === '/health') {
      return sendJson(res, 200, {
        ok: true,
        app: 'suivi-bancaire',
        version: APP_VERSION,
        dialect: DIALECT,
        uptime_s: Math.round(process.uptime()),
      });
    }

    // Connexion / Déconnexion
    if (method === 'POST' && p === '/login') {
      const raw = (await readBodyBuffer(req)).toString('utf8');
      const ct = req.headers['content-type'] || '';
      let user = '';
      let pass = '';
      if (ct.includes('application/json')) {
        const j = JSON.parse(raw || '{}');
        user = j.user || '';
        pass = j.pass || '';
      } else {
        const sp = new URLSearchParams(raw);
        user = sp.get('user') || '';
        pass = sp.get('pass') || '';
      }
      if (user === ADMIN_USER && pass === ADMIN_PASS) {
        const secure = req.headers['x-forwarded-proto'] === 'https' ? '; Secure' : '';
        res.writeHead(ct.includes('application/json') ? 200 : 302, {
          'Set-Cookie': `sb_auth=${encodeURIComponent(makeToken())}; Path=/; HttpOnly; SameSite=Lax; Max-Age=${30 * 86400}${secure}`,
          ...(ct.includes('application/json') ? { 'Content-Type': 'application/json' } : { Location: '/' }),
        });
        return res.end(ct.includes('application/json') ? JSON.stringify({ ok: true }) : '');
      }
      if (ct.includes('application/json')) return sendJson(res, 401, { error: 'Identifiant ou mot de passe incorrect.' });
      return sendHtml(res, 401, LOGIN_PAGE('Identifiant ou mot de passe incorrect.'));
    }

    if (p === '/logout') {
      res.writeHead(302, {
        'Set-Cookie': 'sb_auth=; Path=/; HttpOnly; Max-Age=0; SameSite=Lax',
        Location: '/',
      });
      return res.end();
    }

    // Vérification d'authentification
    if (!isAuthed(req, q)) {
      if (p.startsWith('/api/')) return sendJson(res, 401, { error: 'Non authentifié.' });
      return sendHtml(res, 200, LOGIN_PAGE());
    }

    // Page principale SPA
    if (method === 'GET' && (p === '/' || p === '/index.html')) {
      const html = fs.readFileSync(INDEX_FILE, 'utf8');
      return sendHtml(res, 200, html);
    }

    // ---------- API : Métadonnées & Dashboard ----------
    if (method === 'GET' && p === '/api/meta') {
      return sendJson(res, 200, {
        version: APP_VERSION,
        dialect: DIALECT,
        user: currentUser(req),
        banques: BANQUES_ALGERIE,
        types_op: TYPES_OP,
        statuts_cheque: STATUT_LABELS,
        settings: await getAllSettings(),
      });
    }

    if (method === 'GET' && p === '/api/dashboard') {
      const settings = await getAllSettings();
      const alertDays = Math.max(1, parseInt(settings.alerte_echeance_jours, 10) || 7);
      const comptes = await getComptesWithStats();
      const totalSolde = Math.round(comptes.reduce((s, c) => s + c.solde_calcule, 0) * 100) / 100;
      const totalPrevisionnel = Math.round(comptes.reduce((s, c) => s + c.solde_previsionnel, 0) * 100) / 100;

      const allCheques = await all(
        `SELECT ch.*, c.nom AS compte_nom
         FROM cheques ch
         LEFT JOIN comptes c ON c.id = ch.compte_id
         ORDER BY ch.date_echeance ASC`
      );
      const enAttente = allCheques.filter((c) => ['emis', 'presente'].includes(c.statut));
      const emisAttente = enAttente.filter((c) => c.sens === 'emis');
      const recusAttente = enAttente.filter((c) => c.sens === 'recu');
      const totalAttente = Math.round(enAttente.reduce((s, c) => s + Number(c.montant || 0), 0) * 100) / 100;
      const totalEmisAttente = Math.round(emisAttente.reduce((s, c) => s + Number(c.montant || 0), 0) * 100) / 100;
      const totalRecusAttente = Math.round(recusAttente.reduce((s, c) => s + Number(c.montant || 0), 0) * 100) / 100;

      const today = todayIso();
      const horizon = new Date(Date.now() + alertDays * 864e5).toISOString().slice(0, 10);
      const echeancesProches = enAttente
        .filter((c) => c.date_echeance && c.date_echeance <= horizon)
        .map((c) => ({ ...c, en_retard: c.date_echeance < today }));

      const ecarts = comptes.filter((c) => c.a_ecart);
      const totalEcartAbs = Math.round(ecarts.reduce((s, c) => s + Math.abs(c.ecart || 0), 0) * 100) / 100;

      // Statistiques mensuelles (6 derniers mois avec données ou courants)
      const monthlyRows = await all(
        `SELECT SUBSTR(date_op, 1, 7) AS mois,
                COALESCE(SUM(credit), 0) AS credits,
                COALESCE(SUM(debit), 0) AS debits,
                COUNT(*) AS nb
         FROM operations
         GROUP BY SUBSTR(date_op, 1, 7)
         ORDER BY mois DESC
         LIMIT 6`
      );
      monthlyRows.reverse();

      const statutCounts = { emis: 0, presente: 0, encaisse: 0, rejete: 0, annule: 0 };
      const statutMontants = { emis: 0, presente: 0, encaisse: 0, rejete: 0, annule: 0 };
      for (const ch of allCheques) {
        if (statutCounts[ch.statut] !== undefined) {
          statutCounts[ch.statut]++;
          statutMontants[ch.statut] += Number(ch.montant || 0);
        }
      }

      const recentOps = await all(
        `SELECT o.*, c.nom AS compte_nom, c.banque AS compte_banque
         FROM operations o
         LEFT JOIN comptes c ON c.id = o.compte_id
         ORDER BY o.date_op DESC, o.id DESC
         LIMIT 10`
      );

      return sendJson(res, 200, {
        kpis: {
          solde_total: totalSolde,
          solde_previsionnel: totalPrevisionnel,
          nb_comptes: comptes.length,
          nb_cheques_attente: enAttente.length,
          total_cheques_attente: totalAttente,
          nb_emis_attente: emisAttente.length,
          total_emis_attente: totalEmisAttente,
          nb_recus_attente: recusAttente.length,
          total_recus_attente: totalRecusAttente,
          nb_echeances_proches: echeancesProches.length,
          nb_echeances_retard: echeancesProches.filter((c) => c.en_retard).length,
          total_echeances_proches: Math.round(echeancesProches.reduce((s, c) => s + Number(c.montant || 0), 0) * 100) / 100,
          nb_ecarts: ecarts.length,
          total_ecart_abs: totalEcartAbs,
          alerte_echeance_jours: alertDays,
        },
        comptes,
        ecarts,
        echeances_proches: echeancesProches.slice(0, 12),
        monthly: monthlyRows.map((m) => ({
          mois: m.mois,
          credits: Math.round(Number(m.credits || 0) * 100) / 100,
          debits: Math.round(Number(m.debits || 0) * 100) / 100,
          nb: Number(m.nb || 0),
        })),
        statuts_cheques: { counts: statutCounts, montants: statutMontants },
        recent_operations: recentOps,
      });
    }

    // ---------- API : Comptes bancaires ----------
    if (method === 'GET' && p === '/api/comptes') {
      return sendJson(res, 200, { comptes: await getComptesWithStats() });
    }

    if (method === 'POST' && p === '/api/comptes') {
      const b = await readJson(req);
      if (!b.nom || !b.banque) return sendJson(res, 400, { error: 'Le nom et la banque sont obligatoires.' });
      const ins = await run(
        'INSERT INTO comptes(nom, banque, numero_compte, agence, devise, solde_initial, solde_releve, solde_releve_date, created_at, updated_at) VALUES(?,?,?,?,?,?,?,?,?,?)',
        String(b.nom).trim(),
        String(b.banque).trim(),
        String(b.numero_compte || '').trim(),
        String(b.agence || '').trim(),
        String(b.devise || 'DZD').trim(),
        Number(b.solde_initial || 0),
        b.solde_releve !== '' && b.solde_releve !== null && b.solde_releve !== undefined ? Number(b.solde_releve) : null,
        b.solde_releve_date || null,
        nowIso(),
        nowIso()
      );
      return sendJson(res, 201, { id: ins.lastInsertRowid, compte: await one('SELECT * FROM comptes WHERE id = ?', ins.lastInsertRowid) });
    }

    const compteMatch = p.match(/^\/api\/comptes\/(\d+)$/);
    if (compteMatch && method === 'PUT') {
      const id = Number(compteMatch[1]);
      const b = await readJson(req);
      const cur = await one('SELECT * FROM comptes WHERE id = ?', id);
      if (!cur) return sendJson(res, 404, { error: 'Compte introuvable.' });
      await run(
        'UPDATE comptes SET nom=?, banque=?, numero_compte=?, agence=?, devise=?, solde_initial=?, solde_releve=?, solde_releve_date=?, actif=?, updated_at=? WHERE id=?',
        b.nom !== undefined ? String(b.nom).trim() : cur.nom,
        b.banque !== undefined ? String(b.banque).trim() : cur.banque,
        b.numero_compte !== undefined ? String(b.numero_compte).trim() : cur.numero_compte,
        b.agence !== undefined ? String(b.agence).trim() : cur.agence,
        b.devise !== undefined ? String(b.devise).trim() : cur.devise,
        b.solde_initial !== undefined ? Number(b.solde_initial) : cur.solde_initial,
        b.solde_releve === '' || b.solde_releve === null ? null : b.solde_releve !== undefined ? Number(b.solde_releve) : cur.solde_releve,
        b.solde_releve_date !== undefined ? b.solde_releve_date || null : cur.solde_releve_date,
        b.actif !== undefined ? (b.actif ? 1 : 0) : cur.actif,
        nowIso(),
        id
      );
      return sendJson(res, 200, { ok: true, compte: await one('SELECT * FROM comptes WHERE id = ?', id) });
    }

    if (compteMatch && method === 'DELETE') {
      const id = Number(compteMatch[1]);
      await run('DELETE FROM operations WHERE compte_id = ?', id);
      await run('UPDATE cheques SET compte_id = NULL WHERE compte_id = ?', id);
      await run('DELETE FROM comptes WHERE id = ?', id);
      return sendJson(res, 200, { ok: true });
    }

    const soldeReleveMatch = p.match(/^\/api\/comptes\/(\d+)\/solde-releve$/);
    if (soldeReleveMatch && method === 'POST') {
      const id = Number(soldeReleveMatch[1]);
      const b = await readJson(req);
      const val = b.solde_releve === '' || b.solde_releve === null ? null : Number(b.solde_releve);
      await run(
        'UPDATE comptes SET solde_releve = ?, solde_releve_date = ?, updated_at = ? WHERE id = ?',
        val,
        b.solde_releve_date || (val !== null ? todayIso() : null),
        nowIso(),
        id
      );
      return sendJson(res, 200, { ok: true });
    }

    // ---------- API : Opérations bancaires ----------
    if (method === 'GET' && p === '/api/operations') {
      const conds = [];
      const params = [];
      if (q.get('compte_id')) {
        conds.push('o.compte_id = ?');
        params.push(Number(q.get('compte_id')));
      }
      if (q.get('type_op')) {
        conds.push('o.type_op = ?');
        params.push(q.get('type_op'));
      }
      if (q.get('rapproche') === '1' || q.get('rapproche') === '0') {
        conds.push('o.rapproche = ?');
        params.push(Number(q.get('rapproche')));
      }
      if (q.get('date_from')) {
        conds.push('o.date_op >= ?');
        params.push(q.get('date_from'));
      }
      if (q.get('date_to')) {
        conds.push('o.date_op <= ?');
        params.push(q.get('date_to'));
      }
      if (q.get('search')) {
        const s = `%${q.get('search').trim().toLowerCase()}%`;
        conds.push('(LOWER(o.libelle) LIKE ? OR LOWER(o.reference) LIKE ? OR LOWER(o.cheque_numero) LIKE ? OR LOWER(o.categorie) LIKE ?)');
        params.push(s, s, s, s);
      }
      const where = conds.length ? 'WHERE ' + conds.join(' AND ') : '';
      const limit = Math.min(1000, Math.max(1, parseInt(q.get('limit'), 10) || 300));
      const offset = Math.max(0, parseInt(q.get('offset'), 10) || 0);
      const rows = await all(
        `SELECT o.*, c.nom AS compte_nom, c.banque AS compte_banque, ch.numero AS linked_cheque_numero
         FROM operations o
         LEFT JOIN comptes c ON c.id = o.compte_id
         LEFT JOIN cheques ch ON ch.id = o.cheque_id
         ${where}
         ORDER BY o.date_op DESC, o.id DESC
         LIMIT ? OFFSET ?`,
        ...params,
        limit,
        offset
      );
      const totals = await one(
        `SELECT COUNT(*) AS count, COALESCE(SUM(debit),0) AS total_debit, COALESCE(SUM(credit),0) AS total_credit FROM operations o ${where}`,
        ...params
      );
      return sendJson(res, 200, {
        operations: rows,
        total: Number(totals?.count || 0),
        total_debit: Math.round(Number(totals?.total_debit || 0) * 100) / 100,
        total_credit: Math.round(Number(totals?.total_credit || 0) * 100) / 100,
      });
    }

    if (method === 'POST' && p === '/api/operations') {
      const b = await readJson(req);
      if (!b.compte_id || !b.date_op || !b.libelle) {
        return sendJson(res, 400, { error: 'Compte, date et libellé sont obligatoires.' });
      }
      const debit = Math.max(0, Number(b.debit || 0));
      const credit = Math.max(0, Number(b.credit || 0));
      const libelle = String(b.libelle).trim();
      const reference = String(b.reference || '').trim();
      const chqNum = String(b.cheque_numero || '').trim() || extractChequeNumero(libelle, reference);
      const typeOp = TYPES_OP.includes(b.type_op) ? b.type_op : detectTypeOp(libelle, debit, credit);
      const hash = makeDedupeHash(b.compte_id, b.date_op, debit, credit, libelle);

      const ins = await run(
        'INSERT INTO operations(compte_id, date_op, date_valeur, libelle, reference, cheque_numero, type_op, categorie, debit, credit, solde_ligne, dedupe_hash, notes, created_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
        Number(b.compte_id),
        b.date_op,
        b.date_valeur || b.date_op,
        libelle,
        reference,
        chqNum,
        typeOp,
        String(b.categorie || '').trim(),
        debit,
        credit,
        b.solde_ligne !== '' && b.solde_ligne !== null && b.solde_ligne !== undefined ? Number(b.solde_ligne) : null,
        hash,
        String(b.notes || '').trim(),
        nowIso()
      );
      return sendJson(res, 201, { id: ins.lastInsertRowid, operation: await one('SELECT * FROM operations WHERE id = ?', ins.lastInsertRowid) });
    }

    const opMatch = p.match(/^\/api\/operations\/(\d+)$/);
    if (opMatch && method === 'PUT') {
      const id = Number(opMatch[1]);
      const cur = await one('SELECT * FROM operations WHERE id = ?', id);
      if (!cur) return sendJson(res, 404, { error: 'Opération introuvable.' });
      const b = await readJson(req);
      const lib = b.libelle !== undefined ? String(b.libelle).trim() : cur.libelle;
      const deb = b.debit !== undefined ? Math.max(0, Number(b.debit)) : cur.debit;
      const cred = b.credit !== undefined ? Math.max(0, Number(b.credit)) : cur.credit;
      const dateOp = b.date_op || cur.date_op;
      const cid = b.compte_id ? Number(b.compte_id) : cur.compte_id;
      const hash = makeDedupeHash(cid, dateOp, deb, cred, lib);

      await run(
        'UPDATE operations SET compte_id=?, date_op=?, date_valeur=?, libelle=?, reference=?, cheque_numero=?, type_op=?, categorie=?, debit=?, credit=?, solde_ligne=?, notes=?, dedupe_hash=? WHERE id=?',
        cid,
        dateOp,
        b.date_valeur !== undefined ? b.date_valeur || null : cur.date_valeur,
        lib,
        b.reference !== undefined ? String(b.reference).trim() : cur.reference,
        b.cheque_numero !== undefined ? String(b.cheque_numero).trim() : cur.cheque_numero,
        b.type_op || cur.type_op,
        b.categorie !== undefined ? String(b.categorie).trim() : cur.categorie,
        deb,
        cred,
        b.solde_ligne === '' || b.solde_ligne === null ? null : b.solde_ligne !== undefined ? Number(b.solde_ligne) : cur.solde_ligne,
        b.notes !== undefined ? String(b.notes).trim() : cur.notes,
        hash,
        id
      );
      return sendJson(res, 200, { ok: true });
    }

    if (opMatch && method === 'DELETE') {
      const id = Number(opMatch[1]);
      await run('UPDATE cheques SET operation_id = NULL WHERE operation_id = ?', id);
      await run('DELETE FROM operations WHERE id = ?', id);
      return sendJson(res, 200, { ok: true });
    }

    // ---------- API : Chèques & Archive ----------
    if (method === 'GET' && p === '/api/cheques') {
      const conds = [];
      const params = [];
      const tab = q.get('tab') || 'tous';
      if (tab === 'emis') conds.push("ch.sens = 'emis'");
      else if (tab === 'recus') conds.push("ch.sens = 'recu'");
      else if (tab === 'attente') conds.push("ch.statut IN ('emis','presente')");
      else if (tab === 'alertes') conds.push("(ch.statut = 'rejete' OR (ch.statut IN ('emis','presente') AND ch.date_echeance <= ?))");
      if (tab === 'alertes') {
        const settings = await getAllSettings();
        const days = Math.max(1, parseInt(settings.alerte_echeance_jours, 10) || 7);
        params.push(new Date(Date.now() + days * 864e5).toISOString().slice(0, 10));
      }
      if (q.get('compte_id')) {
        conds.push('ch.compte_id = ?');
        params.push(Number(q.get('compte_id')));
      }
      if (q.get('sens') && ['emis', 'recu'].includes(q.get('sens'))) {
        conds.push('ch.sens = ?');
        params.push(q.get('sens'));
      }
      if (q.get('statut') && STATUTS_CHEQUE.includes(q.get('statut'))) {
        conds.push('ch.statut = ?');
        params.push(q.get('statut'));
      }
      if (q.get('banque')) {
        conds.push('ch.banque_emettrice = ?');
        params.push(q.get('banque'));
      }
      if (q.get('search')) {
        const s = `%${q.get('search').trim().toLowerCase()}%`;
        conds.push('(LOWER(ch.numero) LIKE ? OR LOWER(ch.beneficiaire) LIKE ? OR LOWER(ch.objet) LIKE ? OR LOWER(ch.banque_emettrice) LIKE ?)');
        params.push(s, s, s, s);
      }
      const where = conds.length ? 'WHERE ' + conds.join(' AND ') : '';
      const rows = await all(
        `SELECT ch.*, c.nom AS compte_nom, c.banque AS compte_banque,
                o.date_op AS op_date, o.libelle AS op_libelle, o.debit AS op_debit, o.credit AS op_credit
         FROM cheques ch
         LEFT JOIN comptes c ON c.id = ch.compte_id
         LEFT JOIN operations o ON o.id = ch.operation_id
         ${where}
         ORDER BY CASE WHEN ch.statut IN ('emis','presente') THEN 0 ELSE 1 END, ch.date_echeance ASC, ch.id DESC`,
        ...params
      );
      const totalMontant = Math.round(rows.reduce((s, r) => s + Number(r.montant || 0), 0) * 100) / 100;
      return sendJson(res, 200, { cheques: rows, count: rows.length, total_montant: totalMontant });
    }

    const chqDetailMatch = p.match(/^\/api\/cheques\/(\d+)$/);
    if (chqDetailMatch && method === 'GET') {
      const id = Number(chqDetailMatch[1]);
      const chq = await one(
        `SELECT ch.*, c.nom AS compte_nom, c.banque AS compte_banque
         FROM cheques ch
         LEFT JOIN comptes c ON c.id = ch.compte_id
         WHERE ch.id = ?`,
        id
      );
      if (!chq) return sendJson(res, 404, { error: 'Chèque introuvable.' });
      const historique = await all('SELECT * FROM cheque_historique WHERE cheque_id = ? ORDER BY created_at DESC, id DESC', id);
      const linked_operation = chq.operation_id
        ? await one('SELECT o.*, c.nom AS compte_nom FROM operations o LEFT JOIN comptes c ON c.id = o.compte_id WHERE o.id = ?', chq.operation_id)
        : null;

      // Opérations candidates au rapprochement
      const candidates = await all(
        `SELECT o.*, c.nom AS compte_nom
         FROM operations o
         LEFT JOIN comptes c ON c.id = o.compte_id
         WHERE o.cheque_id IS NULL
           AND (
             o.cheque_numero = ?
             OR LOWER(o.libelle) LIKE ?
             OR ABS((CASE WHEN ? = 'emis' THEN o.debit ELSE o.credit END) - ?) < 0.05
           )
         ORDER BY (CASE WHEN o.cheque_numero = ? THEN 0 ELSE 1 END), o.date_op DESC
         LIMIT 15`,
        chq.numero,
        `%${chq.numero.toLowerCase()}%`,
        chq.sens,
        Number(chq.montant || 0),
        chq.numero
      );

      return sendJson(res, 200, { cheque: chq, historique, linked_operation, candidates });
    }

    if (method === 'POST' && p === '/api/cheques') {
      const b = await readJson(req);
      if (!b.numero || !b.beneficiaire || !Number(b.montant)) {
        return sendJson(res, 400, { error: 'Numéro de chèque, bénéficiaire et montant sont obligatoires.' });
      }
      const statut = STATUTS_CHEQUE.includes(b.statut) ? b.statut : 'emis';
      const sens = b.sens === 'recu' ? 'recu' : 'emis';
      const ins = await run(
        'INSERT INTO cheques(numero, compte_id, banque_emettrice, sens, beneficiaire, objet, montant, date_emission, date_echeance, date_encaissement, statut, notes, created_at, updated_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
        String(b.numero).trim(),
        b.compte_id ? Number(b.compte_id) : null,
        String(b.banque_emettrice || '').trim(),
        sens,
        String(b.beneficiaire).trim(),
        String(b.objet || '').trim(),
        Math.abs(Number(b.montant)),
        b.date_emission || todayIso(),
        b.date_echeance || b.date_emission || todayIso(),
        statut === 'encaisse' ? b.date_encaissement || todayIso() : null,
        statut,
        String(b.notes || '').trim(),
        nowIso(),
        nowIso()
      );
      const id = ins.lastInsertRowid;
      await logChequeHistory(id, null, statut, b.motif || 'Création du chèque dans l’archive', 'manuel', currentUser(req));

      // Vérifier si une opération bancaire non rapprochée porte déjà ce numéro de chèque
      const matchOp = await one(
        'SELECT * FROM operations WHERE cheque_id IS NULL AND (cheque_numero = ? OR LOWER(libelle) LIKE ?) LIMIT 1',
        String(b.numero).trim(),
        `%${String(b.numero).trim().toLowerCase()}%`
      );
      if (matchOp && b.auto_link !== false) {
        await linkChequeOperation(id, matchOp.id, {
          markEncaisse: true,
          source: 'rapprochement',
          motif: `Rapprochement automatique par N° de chèque (${b.numero}) avec l'opération du ${matchOp.date_op}`,
          user: currentUser(req),
        });
      }

      return sendJson(res, 201, { id, cheque: await one('SELECT * FROM cheques WHERE id = ?', id) });
    }

    if (chqDetailMatch && method === 'PUT') {
      const id = Number(chqDetailMatch[1]);
      const cur = await one('SELECT * FROM cheques WHERE id = ?', id);
      if (!cur) return sendJson(res, 404, { error: 'Chèque introuvable.' });
      const b = await readJson(req);
      const newStatut = b.statut && STATUTS_CHEQUE.includes(b.statut) ? b.statut : cur.statut;
      const dateEnc =
        b.date_encaissement !== undefined
          ? b.date_encaissement || null
          : newStatut === 'encaisse' && !cur.date_encaissement
            ? todayIso()
            : cur.date_encaissement;

      await run(
        'UPDATE cheques SET numero=?, compte_id=?, banque_emettrice=?, sens=?, beneficiaire=?, objet=?, montant=?, date_emission=?, date_echeance=?, date_encaissement=?, statut=?, notes=?, updated_at=? WHERE id=?',
        b.numero !== undefined ? String(b.numero).trim() : cur.numero,
        b.compte_id !== undefined ? (b.compte_id ? Number(b.compte_id) : null) : cur.compte_id,
        b.banque_emettrice !== undefined ? String(b.banque_emettrice).trim() : cur.banque_emettrice,
        b.sens === 'recu' || b.sens === 'emis' ? b.sens : cur.sens,
        b.beneficiaire !== undefined ? String(b.beneficiaire).trim() : cur.beneficiaire,
        b.objet !== undefined ? String(b.objet).trim() : cur.objet,
        b.montant !== undefined ? Math.abs(Number(b.montant)) : cur.montant,
        b.date_emission !== undefined ? b.date_emission : cur.date_emission,
        b.date_echeance !== undefined ? b.date_echeance : cur.date_echeance,
        dateEnc,
        newStatut,
        b.notes !== undefined ? String(b.notes).trim() : cur.notes,
        nowIso(),
        id
      );

      if (newStatut !== cur.statut) {
        await logChequeHistory(id, cur.statut, newStatut, b.motif || 'Modification manuelle du statut', 'manuel', currentUser(req));
      }
      return sendJson(res, 200, { ok: true, cheque: await one('SELECT * FROM cheques WHERE id = ?', id) });
    }

    if (chqDetailMatch && method === 'DELETE') {
      const id = Number(chqDetailMatch[1]);
      const cur = await one('SELECT * FROM cheques WHERE id = ?', id);
      if (cur?.scan_path) {
        try { fs.unlinkSync(path.join(uploadsDir, path.basename(cur.scan_path))); } catch {}
      }
      await run('UPDATE operations SET rapproche = 0, cheque_id = NULL WHERE cheque_id = ?', id);
      await run('DELETE FROM cheque_historique WHERE cheque_id = ?', id);
      await run('DELETE FROM cheques WHERE id = ?', id);
      return sendJson(res, 200, { ok: true });
    }

    // Changement rapide de statut avec motif
    const chqStatutMatch = p.match(/^\/api\/cheques\/(\d+)\/statut$/);
    if (chqStatutMatch && method === 'POST') {
      const id = Number(chqStatutMatch[1]);
      const cur = await one('SELECT * FROM cheques WHERE id = ?', id);
      if (!cur) return sendJson(res, 404, { error: 'Chèque introuvable.' });
      const b = await readJson(req);
      if (!STATUTS_CHEQUE.includes(b.statut)) return sendJson(res, 400, { error: 'Statut invalide.' });
      const dateEnc = b.statut === 'encaisse' ? b.date_encaissement || cur.date_encaissement || todayIso() : cur.date_encaissement;
      await run('UPDATE cheques SET statut = ?, date_encaissement = ?, updated_at = ? WHERE id = ?', b.statut, dateEnc, nowIso(), id);
      await logChequeHistory(id, cur.statut, b.statut, b.motif || `Passage au statut « ${STATUT_LABELS[b.statut]} »`, 'manuel', currentUser(req));
      return sendJson(res, 200, { ok: true, cheque: await one('SELECT * FROM cheques WHERE id = ?', id) });
    }

    // Lien manuel chèque <-> opération
    const chqLinkMatch = p.match(/^\/api\/cheques\/(\d+)\/link$/);
    if (chqLinkMatch && method === 'POST') {
      const id = Number(chqLinkMatch[1]);
      const b = await readJson(req);
      const updated = await linkChequeOperation(id, b.operation_id ? Number(b.operation_id) : null, {
        markEncaisse: b.mark_encaisse !== false,
        source: 'rapprochement',
        motif: b.motif || '',
        user: currentUser(req),
      });
      return sendJson(res, 200, { ok: true, cheque: updated });
    }

    // Archive numérique : upload / lecture / suppression du scan du chèque
    const chqScanMatch = p.match(/^\/api\/cheques\/(\d+)\/scan$/);
    if (chqScanMatch && method === 'POST') {
      const id = Number(chqScanMatch[1]);
      const cur = await one('SELECT * FROM cheques WHERE id = ?', id);
      if (!cur) return sendJson(res, 404, { error: 'Chèque introuvable.' });

      let filename = 'scan.png';
      let mime = 'image/png';
      let buf;

      const ct = req.headers['content-type'] || '';
      if (ct.includes('multipart/form-data')) {
        const mp = parseMultipart(await readBodyBuffer(req), ct);
        if (!mp.file) return sendJson(res, 400, { error: 'Aucun fichier envoyé.' });
        filename = mp.file.filename;
        mime = mp.file.mime;
        buf = mp.file.buffer;
      } else {
        const b = await readJson(req);
        if (!b.content_base64) return sendJson(res, 400, { error: 'Contenu base64 manquant.' });
        filename = path.basename(b.filename || 'scan.png');
        mime = b.mime || 'image/png';
        const cleanB64 = String(b.content_base64).replace(/^data:[^;]+;base64,/, '');
        buf = Buffer.from(cleanB64, 'base64');
      }

      if (!buf.length || buf.length > 15 * 1024 * 1024) {
        return sendJson(res, 400, { error: 'Fichier vide ou supérieur à 15 Mo.' });
      }

      const allowed = ['image/png', 'image/jpeg', 'image/jpg', 'image/webp', 'application/pdf'];
      if (!allowed.includes(mime)) {
        const ext = path.extname(filename).toLowerCase();
        if (ext === '.png') mime = 'image/png';
        else if (ext === '.jpg' || ext === '.jpeg') mime = 'image/jpeg';
        else if (ext === '.webp') mime = 'image/webp';
        else if (ext === '.pdf') mime = 'application/pdf';
        else return sendJson(res, 400, { error: 'Format non supporté (PNG, JPG, WebP ou PDF uniquement).' });
      }

      if (cur.scan_path) {
        try { fs.unlinkSync(path.join(uploadsDir, path.basename(cur.scan_path))); } catch {}
      }

      const ext = mime === 'application/pdf' ? '.pdf' : mime === 'image/jpeg' ? '.jpg' : mime === 'image/webp' ? '.webp' : '.png';
      const storedName = `chq-${id}-${Date.now()}${ext}`;
      fs.writeFileSync(path.join(uploadsDir, storedName), buf);

      await run(
        'UPDATE cheques SET scan_filename=?, scan_mime=?, scan_path=?, updated_at=? WHERE id=?',
        filename,
        mime,
        storedName,
        nowIso(),
        id
      );
      await logChequeHistory(id, cur.statut, cur.statut, `Scan archivé : ${filename}`, 'manuel', currentUser(req));
      return sendJson(res, 200, { ok: true, scan_filename: filename, scan_mime: mime });
    }

    if (chqScanMatch && method === 'GET') {
      const id = Number(chqScanMatch[1]);
      const cur = await one('SELECT scan_filename, scan_mime, scan_path FROM cheques WHERE id = ?', id);
      if (!cur || !cur.scan_path) return sendJson(res, 404, { error: 'Aucun scan archivé pour ce chèque.' });
      const fullPath = path.join(uploadsDir, path.basename(cur.scan_path));
      if (!fs.existsSync(fullPath)) return sendJson(res, 404, { error: 'Fichier introuvable sur le disque.' });
      const data = fs.readFileSync(fullPath);
      res.writeHead(200, {
        'Content-Type': cur.scan_mime || 'application/octet-stream',
        'Content-Disposition': `inline; filename="${encodeURIComponent(cur.scan_filename || 'scan')}"`,
        'Cache-Control': 'private, max-age=3600',
      });
      return res.end(data);
    }

    if (chqScanMatch && method === 'DELETE') {
      const id = Number(chqScanMatch[1]);
      const cur = await one('SELECT * FROM cheques WHERE id = ?', id);
      if (cur?.scan_path) {
        try { fs.unlinkSync(path.join(uploadsDir, path.basename(cur.scan_path))); } catch {}
      }
      await run('UPDATE cheques SET scan_filename=NULL, scan_mime=NULL, scan_path=NULL, updated_at=? WHERE id=?', nowIso(), id);
      return sendJson(res, 200, { ok: true });
    }

    // ---------- API : Rapprochement ----------
    if (method === 'GET' && p === '/api/rapprochement') {
      const pendingCheques = await all(
        `SELECT ch.*, c.nom AS compte_nom
         FROM cheques ch
         LEFT JOIN comptes c ON c.id = ch.compte_id
         WHERE ch.operation_id IS NULL AND ch.statut IN ('emis','presente')
         ORDER BY ch.date_echeance ASC`
      );
      const openOps = await all(
        `SELECT o.*, c.nom AS compte_nom
         FROM operations o
         LEFT JOIN comptes c ON c.id = o.compte_id
         WHERE o.cheque_id IS NULL
         ORDER BY o.date_op DESC`
      );

      const suggestions = pendingCheques.map((ch) => {
        const matches = [];
        for (const op of openOps) {
          let score = 0;
          const reasons = [];
          const opAmt = ch.sens === 'emis' ? Number(op.debit || 0) : Number(op.credit || 0);
          const sameNum =
            (op.cheque_numero && op.cheque_numero === ch.numero) ||
            op.libelle.toLowerCase().includes(ch.numero.toLowerCase());
          const sameAmt = Math.abs(opAmt - Number(ch.montant || 0)) < 0.05;
          const sameCompte = ch.compte_id && Number(ch.compte_id) === Number(op.compte_id);

          if (sameNum) {
            score += 70;
            reasons.push(`N° ${ch.numero} trouvé`);
          }
          if (sameAmt) {
            score += 25;
            reasons.push('Montant exact');
          }
          if (sameCompte && score > 0) {
            score += 5;
            reasons.push('Même compte');
          }
          if (score >= 25) {
            matches.push({ operation: op, score: Math.min(100, score), reasons });
          }
        }
        matches.sort((a, b) => b.score - a.score);
        return { cheque: ch, matches: matches.slice(0, 5) };
      });

      const unlinkedChequeOps = openOps.filter((o) => o.type_op === 'Chèque' || o.cheque_numero);
      return sendJson(res, 200, { suggestions, unlinked_cheque_ops: unlinkedChequeOps });
    }

    if (method === 'POST' && p === '/api/rapprochement/auto') {
      const pendingCheques = await all("SELECT * FROM cheques WHERE operation_id IS NULL AND statut IN ('emis','presente')");
      const openOps = await all('SELECT * FROM operations WHERE cheque_id IS NULL');
      const usedOps = new Set();
      let matched = 0;

      for (const ch of pendingCheques) {
        const candidate = openOps.find((op) => {
          if (usedOps.has(op.id)) return false;
          const sameNum =
            (op.cheque_numero && op.cheque_numero === ch.numero) ||
            op.libelle.toLowerCase().includes(ch.numero.toLowerCase());
          if (!sameNum) return false;
          const opAmt = ch.sens === 'emis' ? Number(op.debit || 0) : Number(op.credit || 0);
          return Math.abs(opAmt - Number(ch.montant || 0)) < 0.05 || op.cheque_numero === ch.numero;
        });
        if (candidate) {
          usedOps.add(candidate.id);
          await linkChequeOperation(ch.id, candidate.id, {
            markEncaisse: true,
            source: 'rapprochement',
            motif: `Rapprochement automatique par N° de chèque ${ch.numero}`,
            user: currentUser(req),
          });
          matched++;
        }
      }
      return sendJson(res, 200, { ok: true, matched });
    }

    // ---------- API : Importation PDF / Excel / CSV ----------
    if (method === 'POST' && p === '/api/import/preview') {
      let filename = '';
      let buffer;
      let compte_id = null;
      let target = 'operations';
      let sheetName = null;
      let mapping = null;
      let headerRowIndex = null;

      const ct = req.headers['content-type'] || '';
      if (ct.includes('multipart/form-data')) {
        const mp = parseMultipart(await readBodyBuffer(req), ct);
        if (!mp.file) return sendJson(res, 400, { error: 'Aucun fichier importé.' });
        filename = mp.file.filename;
        buffer = mp.file.buffer;
        compte_id = mp.fields.compte_id ? Number(mp.fields.compte_id) : null;
        target = mp.fields.target || 'operations';
        sheetName = mp.fields.sheetName || null;
        if (mp.fields.mapping) mapping = JSON.parse(mp.fields.mapping);
        if (mp.fields.headerRowIndex !== undefined && mp.fields.headerRowIndex !== '') {
          headerRowIndex = parseInt(mp.fields.headerRowIndex, 10);
        }
      } else {
        const b = await readJson(req);
        if (!b.content_base64 || !b.filename) return sendJson(res, 400, { error: 'Fichier manquant.' });
        filename = path.basename(b.filename);
        const cleanB64 = String(b.content_base64).replace(/^data:[^;]+;base64,/, '');
        buffer = Buffer.from(cleanB64, 'base64');
        compte_id = b.compte_id ? Number(b.compte_id) : null;
        target = b.target || 'operations';
        sheetName = b.sheetName || null;
        mapping = b.mapping || null;
        headerRowIndex = b.headerRowIndex !== undefined && b.headerRowIndex !== null ? Number(b.headerRowIndex) : null;
      }

      const ext = path.extname(filename).toLowerCase();
      let result;
      if (ext === '.pdf') {
        result = await parsePdfStatement(buffer);
      } else if (['.xlsx', '.csv', '.txt'].includes(ext)) {
        result = await parseSpreadsheet(buffer, filename, { target, sheetName, mapping, headerRowIndex });
      } else {
        return sendJson(res, 400, { error: 'Format non pris en charge. Utilisez un fichier .pdf, .xlsx ou .csv.' });
      }

      // Détection des doublons et pré-détection des chèques correspondants
      let duplicates_count = 0;
      if (target === 'operations' && compte_id) {
        const existingHashes = new Set(
          (await all('SELECT dedupe_hash FROM operations WHERE compte_id = ? AND dedupe_hash IS NOT NULL', compte_id)).map((r) => r.dedupe_hash)
        );
        const openCheques = await all("SELECT id, numero, montant, beneficiaire, statut FROM cheques WHERE statut IN ('emis','presente')");
        const chqByNum = new Map(openCheques.map((c) => [c.numero, c]));

        for (const r of result.rows) {
          const h = makeDedupeHash(compte_id, r.date_op, r.debit, r.credit, r.libelle);
          r.dedupe_hash = h;
          r.is_duplicate = existingHashes.has(h);
          if (r.is_duplicate) duplicates_count++;
          if (r.cheque_numero && chqByNum.has(r.cheque_numero)) {
            r.matched_cheque = chqByNum.get(r.cheque_numero);
          }
        }
      } else if (target === 'cheques') {
        const existingNums = new Set((await all('SELECT numero FROM cheques')).map((r) => r.numero));
        for (const r of result.rows) {
          r.is_duplicate = existingNums.has(r.numero);
          if (r.is_duplicate) duplicates_count++;
        }
      }

      return sendJson(res, 200, {
        filename,
        target,
        ...result,
        duplicates_count,
      });
    }

    if (method === 'POST' && p === '/api/import/confirm') {
      const b = await readJson(req);
      const target = b.target === 'cheques' ? 'cheques' : 'operations';
      const compteId = b.compte_id ? Number(b.compte_id) : null;
      const rows = Array.isArray(b.rows) ? b.rows : [];
      const skipDuplicates = b.skip_duplicates !== false;
      const autoMatchCheques = b.auto_match_cheques !== false;
      const warnings = Array.isArray(b.warnings) ? b.warnings : [];
      const fileType = b.file_type || 'xlsx';
      const sourceTag = fileType === 'pdf' ? 'import_pdf' : 'import_excel';

      if (target === 'operations' && !compteId) {
        return sendJson(res, 400, { error: 'Veuillez sélectionner un compte bancaire de destination.' });
      }

      const impIns = await run(
        'INSERT INTO imports(compte_id, filename, file_type, target, total_rows, imported_rows, skipped_duplicates, warning_count, solde_releve_extrait, warnings_json, created_at) VALUES(?,?,?,?,?,?,?,?,?,?,?)',
        compteId,
        String(b.filename || 'import').slice(0, 200),
        fileType,
        target,
        rows.length + warnings.length,
        0,
        0,
        warnings.length,
        b.solde_releve_extrait !== null && b.solde_releve_extrait !== undefined && b.solde_releve_extrait !== ''
          ? Number(b.solde_releve_extrait)
          : null,
        JSON.stringify(warnings.slice(0, 200)),
        nowIso()
      );
      const importId = impIns.lastInsertRowid;

      let imported = 0;
      let skipped = 0;
      let linkedCheques = 0;

      if (target === 'operations') {
        const existingHashes = new Set(
          (await all('SELECT dedupe_hash FROM operations WHERE compte_id = ? AND dedupe_hash IS NOT NULL', compteId)).map((r) => r.dedupe_hash)
        );
        const pendingCheques = await all("SELECT * FROM cheques WHERE operation_id IS NULL AND statut IN ('emis','presente')");

        for (const r of rows) {
          const date_op = parseLocalDate(r.date_op) || r.date_op;
          if (!date_op) continue;
          const debit = Math.max(0, Number(r.debit || 0));
          const credit = Math.max(0, Number(r.credit || 0));
          if (debit === 0 && credit === 0) continue;
          const libelle = String(r.libelle || 'Opération').trim();
          const hash = makeDedupeHash(compteId, date_op, debit, credit, libelle);

          if (skipDuplicates && existingHashes.has(hash)) {
            skipped++;
            continue;
          }
          existingHashes.add(hash);

          const chqNum = String(r.cheque_numero || '').trim() || extractChequeNumero(libelle, r.reference || '');
          const typeOp = TYPES_OP.includes(r.type_op) ? r.type_op : detectTypeOp(libelle, debit, credit);

          const opIns = await run(
            'INSERT INTO operations(compte_id, import_id, date_op, date_valeur, libelle, reference, cheque_numero, type_op, categorie, debit, credit, solde_ligne, dedupe_hash, notes, created_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',
            compteId,
            importId,
            date_op,
            parseLocalDate(r.date_valeur) || date_op,
            libelle,
            String(r.reference || '').trim(),
            chqNum,
            typeOp,
            String(r.categorie || '').trim(),
            debit,
            credit,
            r.solde_ligne !== '' && r.solde_ligne !== null && r.solde_ligne !== undefined ? Number(r.solde_ligne) : null,
            hash,
            String(r.notes || '').trim(),
            nowIso()
          );
          const opId = opIns.lastInsertRowid;
          imported++;

          if (autoMatchCheques) {
            const matchIdx = pendingCheques.findIndex((ch) => {
              if (chqNum && ch.numero === chqNum) return true;
              if (ch.numero && libelle.toLowerCase().includes(ch.numero.toLowerCase())) return true;
              return false;
            });
            if (matchIdx >= 0) {
              const ch = pendingCheques.splice(matchIdx, 1)[0];
              await linkChequeOperation(ch.id, opId, {
                markEncaisse: true,
                source: sourceTag,
                motif: `Détecté dans le relevé importé (${b.filename || 'relevé'}) du ${date_op}`,
                user: currentUser(req),
              });
              linkedCheques++;
            }
          }
        }

        // Mettre à jour le solde du relevé sur le compte si fourni/extrait
        if (
          b.update_solde_releve !== false &&
          b.solde_releve_extrait !== null &&
          b.solde_releve_extrait !== undefined &&
          b.solde_releve_extrait !== ''
        ) {
          await run(
            'UPDATE comptes SET solde_releve = ?, solde_releve_date = ?, updated_at = ? WHERE id = ?',
            Number(b.solde_releve_extrait),
            b.solde_releve_date || todayIso(),
            nowIso(),
            compteId
          );
        }
      } else {
        // Import de chèques
        const existingNums = new Set((await all('SELECT numero FROM cheques')).map((r) => r.numero));
        for (const r of rows) {
          const numero = String(r.numero || '').trim();
          const montant = Math.abs(Number(r.montant || 0));
          if (!numero || montant <= 0) continue;
          if (skipDuplicates && existingNums.has(numero)) {
            skipped++;
            continue;
          }
          existingNums.add(numero);
          const statut = STATUTS_CHEQUE.includes(r.statut) ? r.statut : 'emis';
          const sens = r.sens === 'recu' ? 'recu' : 'emis';
          const chIns = await run(
            'INSERT INTO cheques(numero, compte_id, banque_emettrice, sens, beneficiaire, objet, montant, date_emission, date_echeance, statut, notes, created_at, updated_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)',
            numero,
            compteId,
            String(r.banque_emettrice || '').trim(),
            sens,
            String(r.beneficiaire || 'Non renseigné').trim(),
            String(r.objet || '').trim(),
            montant,
            parseLocalDate(r.date_emission) || todayIso(),
            parseLocalDate(r.date_echeance) || parseLocalDate(r.date_emission) || todayIso(),
            statut,
            String(r.notes || '').trim(),
            nowIso(),
            nowIso()
          );
          await logChequeHistory(
            chIns.lastInsertRowid,
            null,
            statut,
            `Importé depuis ${b.filename || 'fichier'}`,
            sourceTag,
            currentUser(req)
          );
          imported++;
        }
      }

      await run('UPDATE imports SET imported_rows = ?, skipped_duplicates = ? WHERE id = ?', imported, skipped, importId);

      // Vérifier s'il y a un écart de solde suite à cet import
      const compteStats = compteId ? (await getComptesWithStats()).find((c) => c.id === compteId) : null;

      return sendJson(res, 200, {
        ok: true,
        import_id: importId,
        imported_rows: imported,
        skipped_duplicates: skipped,
        linked_cheques: linkedCheques,
        compte_stats: compteStats || null,
      });
    }

    if (method === 'GET' && p === '/api/imports') {
      const rows = await all(
        `SELECT i.*, c.nom AS compte_nom
         FROM imports i
         LEFT JOIN comptes c ON c.id = i.compte_id
         ORDER BY i.created_at DESC, i.id DESC
         LIMIT 50`
      );
      return sendJson(res, 200, {
        imports: rows.map((r) => ({
          ...r,
          warnings: (() => { try { return JSON.parse(r.warnings_json || '[]'); } catch { return []; } })(),
        })),
      });
    }

    const impDelMatch = p.match(/^\/api\/imports\/(\d+)$/);
    if (impDelMatch && method === 'DELETE') {
      const id = Number(impDelMatch[1]);
      const ops = await all('SELECT id FROM operations WHERE import_id = ?', id);
      for (const op of ops) {
        await run('UPDATE cheques SET operation_id = NULL WHERE operation_id = ?', op.id);
      }
      await run('DELETE FROM operations WHERE import_id = ?', id);
      await run('DELETE FROM imports WHERE id = ?', id);
      return sendJson(res, 200, { ok: true, removed_operations: ops.length });
    }

    // ---------- API : Modèles Excel, Exports & Sauvegarde ----------
    if (method === 'GET' && p === '/api/templates/operations.xlsx') {
      const buf = await buildTemplateWorkbook('operations');
      res.writeHead(200, {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': 'attachment; filename="modele-operations-bancaires.xlsx"',
      });
      return res.end(buf);
    }

    if (method === 'GET' && p === '/api/templates/cheques.xlsx') {
      const buf = await buildTemplateWorkbook('cheques');
      res.writeHead(200, {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': 'attachment; filename="modele-archive-cheques.xlsx"',
      });
      return res.end(buf);
    }

    if (method === 'GET' && p === '/api/export/excel') {
      const buf = await buildExcelWorkbook();
      const fname = `Suivi-Bancaire-${todayIso()}.xlsx`;
      res.writeHead(200, {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': `attachment; filename="${fname}"`,
      });
      return res.end(buf);
    }

    if (method === 'GET' && p === '/api/export/pdf') {
      const buf = await buildPdfReport();
      const fname = `Rapport-Suivi-Bancaire-${todayIso()}.pdf`;
      res.writeHead(200, {
        'Content-Type': 'application/pdf',
        'Content-Disposition': `attachment; filename="${fname}"`,
      });
      return res.end(buf);
    }

    if (method === 'GET' && p === '/api/backup/json') {
      const payload = {
        app: 'Suivi Bancaire',
        version: APP_VERSION,
        exported_at: nowIso(),
        settings: await getAllSettings(),
        comptes: await all('SELECT * FROM comptes ORDER BY id'),
        operations: await all('SELECT * FROM operations ORDER BY id'),
        cheques: await all('SELECT * FROM cheques ORDER BY id'),
        cheque_historique: await all('SELECT * FROM cheque_historique ORDER BY id'),
        imports: await all('SELECT * FROM imports ORDER BY id'),
      };
      res.writeHead(200, {
        'Content-Type': 'application/json; charset=utf-8',
        'Content-Disposition': `attachment; filename="sauvegarde-suivi-bancaire-${todayIso()}.json"`,
      });
      return res.end(JSON.stringify(payload, null, 2));
    }

    // ---------- API : Paramètres & Données d'exemple ----------
    if (method === 'GET' && p === '/api/settings') {
      return sendJson(res, 200, { settings: await getAllSettings(), dialect: DIALECT, data_dir: dataDir });
    }

    if (method === 'PUT' && p === '/api/settings') {
      const b = await readJson(req);
      for (const k of Object.keys(DEFAULT_SETTINGS)) {
        if (b[k] !== undefined) await setSetting(k, b[k]);
      }
      return sendJson(res, 200, { ok: true, settings: await getAllSettings() });
    }

    if (method === 'POST' && p === '/api/demo/seed') {
      return sendJson(res, 200, await seedDemoData());
    }

    if (method === 'POST' && p === '/api/demo/clear') {
      return sendJson(res, 200, await clearAllData());
    }

    return sendJson(res, 404, { error: 'Route introuvable.' });
  } catch (err) {
    console.error('[Suivi Bancaire] Erreur:', err);
    return sendJson(res, 500, { error: err?.message || 'Erreur interne du serveur.' });
  }
});

server.listen(PORT, '0.0.0.0', () => {
  console.log(`[Suivi Bancaire v${APP_VERSION}] Démarré sur http://0.0.0.0:${PORT} (base : ${DIALECT}, données : ${dataDir})`);
});
