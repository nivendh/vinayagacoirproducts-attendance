import {
  computeMonthlySummary,
  computeWeeklySummary,
  getCurrentMonthISO,
  getTodayISO,
  readDatabase,
} from './excelStore.js';
import { readSettings, updateSettings } from './settingsStore.js';

export async function syncToGoogleSheets(monthOverride) {
  const settings = readSettings();
  const url = settings.googleSheetsUrl?.trim();
  if (!url) {
    const err = new Error('Google Sheets Web App URL is not configured.');
    err.status = 400;
    throw err;
  }
  if (!url.startsWith('https://script.google.com/')) {
    const err = new Error(
      'URL must be a deployed Google Apps Script Web App URL (https://script.google.com/...).'
    );
    err.status = 400;
    throw err;
  }

  const db = await readDatabase();
  const month = monthOverride || getCurrentMonthISO();
  const advances = db.advances || [];
  const weekly = computeWeeklySummary(db.workers, db.attendance, advances, getTodayISO());
  const summary = computeMonthlySummary(db.workers, db.attendance, advances, month);

  const payload = {
    syncedAt: new Date().toISOString(),
    month,
    weekStart: weekly.weekStart,
    weekEnd: weekly.weekEnd,
    workers: db.workers,
    attendance: db.attendance,
    advances,
    weeklySummary: weekly.workers,
    summary: summary.workers,
  };

  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), 15000);

  try {
    const res = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload),
      redirect: 'follow',
      signal: controller.signal,
    });

    if (!res.ok) {
      throw new Error(`Google Sheets returned HTTP ${res.status}`);
    }

    const updated = updateSettings({
      lastSyncAt: new Date().toISOString(),
      lastSyncStatus: 'success',
      lastSyncMessage: `Synced ${db.workers.length} workers, ${db.attendance.length} attendance & ${advances.length} advance records.`,
    });
    return {
      ok: true,
      workersCount: db.workers.length,
      attendanceCount: db.attendance.length,
      settings: updated,
    };
  } catch (err) {
    const msg =
      err.name === 'AbortError'
        ? 'Sync timed out after 15 seconds.'
        : err.message || 'Failed to reach Google Sheets URL.';
    updateSettings({
      lastSyncAt: new Date().toISOString(),
      lastSyncStatus: 'error',
      lastSyncMessage: msg,
    });
    const outErr = new Error(msg);
    outErr.status = 502;
    throw outErr;
  } finally {
    clearTimeout(timeout);
  }
}

export function triggerAutoSyncIfEnabled(monthOverride) {
  const settings = readSettings();
  if (!settings.autoSync || !settings.googleSheetsUrl) return;
  syncToGoogleSheets(monthOverride).catch((err) => {
    console.warn('Auto-sync to Google Sheets failed:', err.message);
  });
}
