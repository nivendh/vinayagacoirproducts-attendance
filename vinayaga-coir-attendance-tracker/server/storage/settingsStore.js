import fs from 'node:fs';
import path from 'node:path';
import { DATA_DIR } from './excelStore.js';

const SETTINGS_FILE = path.join(DATA_DIR, 'settings.json');

const DEFAULT_SETTINGS = {
  googleSheetsUrl: '',
  autoSync: false,
  lastSyncAt: '',
  lastSyncStatus: '',
  lastSyncMessage: '',
};

export function readSettings() {
  fs.mkdirSync(DATA_DIR, { recursive: true });
  if (!fs.existsSync(SETTINGS_FILE)) {
    return { ...DEFAULT_SETTINGS };
  }
  try {
    const raw = JSON.parse(fs.readFileSync(SETTINGS_FILE, 'utf8'));
    return { ...DEFAULT_SETTINGS, ...raw };
  } catch {
    return { ...DEFAULT_SETTINGS };
  }
}

export function updateSettings(patch) {
  const current = readSettings();
  const next = {
    ...current,
    ...(patch.googleSheetsUrl !== undefined
      ? { googleSheetsUrl: String(patch.googleSheetsUrl || '').trim() }
      : {}),
    ...(patch.autoSync !== undefined ? { autoSync: Boolean(patch.autoSync) } : {}),
    ...(patch.lastSyncAt !== undefined ? { lastSyncAt: patch.lastSyncAt } : {}),
    ...(patch.lastSyncStatus !== undefined
      ? { lastSyncStatus: patch.lastSyncStatus }
      : {}),
    ...(patch.lastSyncMessage !== undefined
      ? { lastSyncMessage: patch.lastSyncMessage }
      : {}),
  };
  fs.mkdirSync(DATA_DIR, { recursive: true });
  fs.writeFileSync(SETTINGS_FILE, JSON.stringify(next, null, 2), 'utf8');
  return next;
}
