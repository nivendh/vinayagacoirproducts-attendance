import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { DATA_DIR } from './storage/excelStore.js';

const AUTH_FILE = path.join(DATA_DIR, 'auth.json');
const SESSION_TTL_MS = 1000 * 60 * 60 * 24 * 7; // 7 days

// Active sessions stored in memory: token -> { username, expiresAt }
const sessions = new Map();

function hashPassword(password, salt) {
  return crypto.scryptSync(String(password), salt, 64).toString('hex');
}

function createAuthRecord(username, password) {
  const salt = crypto.randomBytes(16).toString('hex');
  return {
    username,
    salt,
    passwordHash: hashPassword(password, salt),
    isDefaultPassword: password === 'admin123',
    updatedAt: new Date().toISOString(),
  };
}

function loadOrCreateAuth() {
  fs.mkdirSync(DATA_DIR, { recursive: true });
  if (fs.existsSync(AUTH_FILE)) {
    return JSON.parse(fs.readFileSync(AUTH_FILE, 'utf8'));
  }
  const initialPassword = process.env.ADMIN_PASSWORD || 'admin123';
  const record = createAuthRecord(process.env.ADMIN_USERNAME || 'admin', initialPassword);
  fs.writeFileSync(AUTH_FILE, JSON.stringify(record, null, 2), 'utf8');
  return record;
}

export function getAuthMeta() {
  const rec = loadOrCreateAuth();
  return {
    username: rec.username,
    isDefaultPassword: Boolean(rec.isDefaultPassword),
    updatedAt: rec.updatedAt,
  };
}

export function verifyCredentials(username, password) {
  const rec = loadOrCreateAuth();
  const userMatches =
    String(username || '').trim().toLowerCase() === rec.username.toLowerCase();
  if (!userMatches) return false;
  const candidateHash = hashPassword(String(password || ''), rec.salt);
  const a = Buffer.from(candidateHash, 'hex');
  const b = Buffer.from(rec.passwordHash, 'hex');
  if (a.length !== b.length) return false;
  return crypto.timingSafeEqual(a, b);
}

export function createSession(username) {
  const token = crypto.randomBytes(32).toString('hex');
  const expiresAt = Date.now() + SESSION_TTL_MS;
  sessions.set(token, { username, expiresAt });
  return { token, expiresAt };
}

export function validateSession(token) {
  if (!token) return null;
  const sess = sessions.get(token);
  if (!sess) return null;
  if (Date.now() > sess.expiresAt) {
    sessions.delete(token);
    return null;
  }
  return sess;
}

export function revokeSession(token) {
  if (token) sessions.delete(token);
}

export function changePassword(currentPassword, newPassword) {
  const rec = loadOrCreateAuth();
  if (!verifyCredentials(rec.username, currentPassword)) {
    const err = new Error('Current password is incorrect.');
    err.status = 401;
    throw err;
  }
  if (!newPassword || String(newPassword).length < 6) {
    const err = new Error('New password must be at least 6 characters.');
    err.status = 400;
    throw err;
  }
  const updated = createAuthRecord(rec.username, String(newPassword));
  updated.isDefaultPassword = false;
  fs.writeFileSync(AUTH_FILE, JSON.stringify(updated, null, 2), 'utf8');
  return getAuthMeta();
}

export function extractToken(req) {
  const authHeader = req.headers.authorization || '';
  if (authHeader.startsWith('Bearer ')) {
    return authHeader.slice(7).trim();
  }
  if (req.query?.token) {
    return String(req.query.token).trim();
  }
  return '';
}

export function requireAuth(req, res, next) {
  const token = extractToken(req);
  const sess = validateSession(token);
  if (!sess) {
    return res.status(401).json({ error: 'Unauthorized. Please log in.' });
  }
  req.admin = sess;
  req.token = token;
  next();
}
