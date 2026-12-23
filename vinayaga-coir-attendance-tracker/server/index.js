import express from 'express';
import cors from 'cors';
import fs from 'node:fs';
import {
  COMPANY_NAME,
  COMPANY_OWNER,
  EXCEL_PATH,
  addAdvance,
  addWorker,
  computeMonthlySummary,
  computeWeeklySummary,
  deleteAdvance,
  deleteWorker,
  ensureInitialized,
  getCurrentMonthISO,
  getTodayISO,
  readDatabase,
  saveAttendanceBulk,
  updateWorker,
} from './storage/excelStore.js';
import {
  changePassword,
  createSession,
  extractToken,
  getAuthMeta,
  requireAuth,
  revokeSession,
  verifyCredentials,
} from './auth.js';
import { readSettings, updateSettings } from './storage/settingsStore.js';
import {
  syncToGoogleSheets,
  triggerAutoSyncIfEnabled,
} from './storage/googleSheetsSync.js';

const app = express();
const PORT = Number(process.env.PORT) || 4000;

app.use(cors());
app.use(express.json());

// Public health check
app.get('/api/health', async (_req, res) => {
  try {
    await ensureInitialized();
    const stat = fs.statSync(EXCEL_PATH);
    res.json({
      ok: true,
      companyName: COMPANY_NAME,
      ownerName: COMPANY_OWNER,
      spreadsheetPath: EXCEL_PATH,
      fileSizeBytes: stat.size,
      lastModified: stat.mtime.toISOString(),
    });
  } catch (err) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

// Auth endpoints
app.post('/api/auth/login', (req, res) => {
  const { username, password } = req.body || {};
  if (!verifyCredentials(username, password)) {
    return res.status(401).json({ error: 'Invalid username or password.' });
  }
  const meta = getAuthMeta();
  const { token, expiresAt } = createSession(meta.username);
  res.json({ token, expiresAt, admin: meta });
});

app.post('/api/auth/logout', (req, res) => {
  revokeSession(extractToken(req));
  res.json({ ok: true });
});

app.get('/api/auth/me', requireAuth, (_req, res) => {
  res.json({ admin: getAuthMeta() });
});

app.post('/api/auth/change-password', requireAuth, (req, res) => {
  try {
    const { currentPassword, newPassword } = req.body || {};
    const admin = changePassword(currentPassword, newPassword);
    res.json({ ok: true, admin });
  } catch (err) {
    res.status(err.status || 500).json({ error: err.message });
  }
});

// All routes below require admin authentication
app.use('/api', requireAuth);

// Workers CRUD
app.get('/api/workers', async (_req, res) => {
  try {
    const db = await readDatabase();
    res.json({ workers: db.workers });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/workers', async (req, res) => {
  try {
    const worker = await addWorker(req.body || {});
    triggerAutoSyncIfEnabled();
    res.status(201).json({ worker });
  } catch (err) {
    res.status(err.status || 500).json({ error: err.message });
  }
});

app.put('/api/workers/:id', async (req, res) => {
  try {
    const worker = await updateWorker(req.params.id, req.body || {});
    triggerAutoSyncIfEnabled();
    res.json({ worker });
  } catch (err) {
    res.status(err.status || 500).json({ error: err.message });
  }
});

app.delete('/api/workers/:id', async (req, res) => {
  try {
    const worker = await deleteWorker(req.params.id);
    triggerAutoSyncIfEnabled();
    res.json({ worker });
  } catch (err) {
    res.status(err.status || 500).json({ error: err.message });
  }
});

// Salary Advances CRUD
app.get('/api/advances', async (_req, res) => {
  try {
    const db = await readDatabase();
    const sorted = [...(db.advances || [])].sort((a, b) => {
      if (a.date !== b.date) return b.date.localeCompare(a.date);
      return String(b.id).localeCompare(String(a.id));
    });
    res.json({ advances: sorted });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/advances', async (req, res) => {
  try {
    const advance = await addAdvance(req.body || {});
    triggerAutoSyncIfEnabled(String(advance.date).slice(0, 7));
    res.status(201).json({ advance });
  } catch (err) {
    res.status(err.status || 500).json({ error: err.message });
  }
});

app.delete('/api/advances/:id', async (req, res) => {
  try {
    const advance = await deleteAdvance(req.params.id);
    triggerAutoSyncIfEnabled();
    res.json({ advance });
  } catch (err) {
    res.status(err.status || 500).json({ error: err.message });
  }
});

// Attendance for a specific date (merges active workers + existing records)
app.get('/api/attendance', async (req, res) => {
  try {
    const date = String(req.query.date || getTodayISO());
    const db = await readDatabase();
    const recordsByWorker = new Map(
      db.attendance.filter((r) => r.date === date).map((r) => [r.workerId, r])
    );

    const activeWorkers = db.workers.filter((w) => w.status === 'Active');
    const entries = activeWorkers.map((w) => {
      const rec = recordsByWorker.get(w.id);
      return {
        workerId: w.id,
        workerName: w.name,
        role: w.role,
        shift: rec?.shift || w.shift || 'General',
        dailyWage: w.dailyWage,
        date,
        status: rec?.status || '',
        checkIn: rec?.checkIn || '',
        checkOut: rec?.checkOut || '',
        hours: rec?.hours || 0,
        overtime: rec?.overtime || 0,
        notes: rec?.notes || '',
        updatedAt: rec?.updatedAt || '',
        isSaved: Boolean(rec),
      };
    });

    res.json({ date, entries });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/attendance/bulk', async (req, res) => {
  try {
    const { date, records } = req.body || {};
    const saved = await saveAttendanceBulk(date, records);
    triggerAutoSyncIfEnabled(String(date).slice(0, 7));
    res.json({ date, savedCount: saved.length, records: saved });
  } catch (err) {
    res.status(err.status || 500).json({ error: err.message });
  }
});

// Weekly Salary Summary (includes advance deduction -> netPay)
app.get('/api/summary/weekly', async (req, res) => {
  try {
    const weekStart = String(req.query.weekStart || getTodayISO());
    const db = await readDatabase();
    const weekly = computeWeeklySummary(
      db.workers,
      db.attendance,
      db.advances || [],
      weekStart
    );
    res.json(weekly);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Monthly Summary (includes advance deduction -> netPay)
app.get('/api/summary', async (req, res) => {
  try {
    const month = String(req.query.month || getCurrentMonthISO());
    const db = await readDatabase();
    const summary = computeMonthlySummary(
      db.workers,
      db.attendance,
      db.advances || [],
      month
    );
    res.json(summary);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Settings & Google Sheets Sync
app.get('/api/settings', (_req, res) => {
  res.json({ settings: readSettings() });
});

app.put('/api/settings', (req, res) => {
  const settings = updateSettings({
    googleSheetsUrl: req.body?.googleSheetsUrl,
    autoSync: req.body?.autoSync,
  });
  res.json({ settings });
});

app.post('/api/sync/google-sheets', async (req, res) => {
  try {
    const result = await syncToGoogleSheets(req.body?.month);
    res.json(result);
  } catch (err) {
    res.status(err.status || 500).json({ error: err.message });
  }
});

// Download live Excel spreadsheet database
app.get('/api/export/excel', async (_req, res) => {
  try {
    await ensureInitialized();
    res.download(EXCEL_PATH, 'vinayaga-coir-attendance.xlsx');
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

ensureInitialized()
  .then(() => {
    app.listen(PORT, () => {
      console.log(`${COMPANY_NAME} API running on http://localhost:${PORT}`);
      console.log(`Owner: ${COMPANY_OWNER}`);
      console.log(`Excel database: ${EXCEL_PATH}`);
    });
  })
  .catch((err) => {
    console.error('Failed to initialize Excel database:', err);
    process.exit(1);
  });
