import ExcelJS from 'exceljs';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

export const DATA_DIR = path.resolve(__dirname, '..', '..', 'data');
export const EXCEL_PATH = path.join(DATA_DIR, 'attendance.xlsx');
const TEMP_PATH = path.join(DATA_DIR, 'attendance.tmp.xlsx');

export const COMPANY_NAME = 'Vinayaga Coir Products';
export const COMPANY_OWNER = 'G Senthilkumar';

const STANDARD_HOURS = 8;

export const VALID_STATUSES = ['Present', 'Absent', 'Late', 'Half Day', 'Leave'];
export const DEFAULT_SHIFTS = ['Morning', 'General', 'Evening', 'Night'];

const STATUS_STYLES = {
  Present: { fill: 'FFDCFCE7', font: 'FF166534' },
  Absent: { fill: 'FFFEE2E2', font: 'FF991B1B' },
  Late: { fill: 'FFFEF3C7', font: 'FF92400E' },
  'Half Day': { fill: 'FFDBEAFE', font: 'FF1E40AF' },
  Leave: { fill: 'FFEDE9FE', font: 'FF5B21B6' },
};

const SEED_WORKERS = [
  {
    id: 'W001',
    name: 'Arun Kumar',
    role: 'Machine Operator',
    shift: 'Morning',
    phone: '9876501001',
    dailyWage: 750,
    status: 'Active',
    joinedDate: '2025-01-10',
  },
  {
    id: 'W002',
    name: 'Priya Sharma',
    role: 'Quality Inspector',
    shift: 'General',
    phone: '9876501002',
    dailyWage: 800,
    status: 'Active',
    joinedDate: '2025-02-15',
  },
  {
    id: 'W003',
    name: 'Karthik Raj',
    role: 'Line Supervisor',
    shift: 'Morning',
    phone: '9876501003',
    dailyWage: 950,
    status: 'Active',
    joinedDate: '2024-11-01',
  },
  {
    id: 'W004',
    name: 'Divya Nair',
    role: 'Inventory Clerk',
    shift: 'General',
    phone: '9876501004',
    dailyWage: 650,
    status: 'Active',
    joinedDate: '2025-03-20',
  },
  {
    id: 'W005',
    name: 'Suresh Babu',
    role: 'Dispatch Driver',
    shift: 'Evening',
    phone: '9876501005',
    dailyWage: 700,
    status: 'Active',
    joinedDate: '2025-04-05',
  },
];

// Simple in-process write mutex so concurrent API requests never corrupt the file.
let writeQueue = Promise.resolve();
function withWriteLock(fn) {
  const next = writeQueue.then(fn, fn);
  writeQueue = next.catch(() => {});
  return next;
}

export function getTodayISO() {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function getCurrentMonthISO() {
  return getTodayISO().slice(0, 7);
}

function toISODate(dt) {
  const y = dt.getFullYear();
  const m = String(dt.getMonth() + 1).padStart(2, '0');
  const d = String(dt.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

/**
 * Returns the Monday-Sunday 7-day range containing `dateISO`.
 */
export function getWeekRange(dateISO) {
  const raw = /^\d{4}-\d{2}-\d{2}$/.test(String(dateISO || ''))
    ? String(dateISO)
    : getTodayISO();
  const [y, m, d] = raw.split('-').map(Number);
  const dt = new Date(y, m - 1, d);
  const day = dt.getDay(); // 0=Sun, 1=Mon...
  const diffToMonday = day === 0 ? -6 : 1 - day;
  dt.setDate(dt.getDate() + diffToMonday);

  const dayNames = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
  const dates = [];
  for (let i = 0; i < 7; i++) {
    const cur = new Date(dt);
    cur.setDate(dt.getDate() + i);
    dates.push({
      date: toISODate(cur),
      label: dayNames[i],
    });
  }
  return {
    weekStart: dates[0].date,
    weekEnd: dates[6].date,
    days: dates,
  };
}

export function calculateHours(checkIn, checkOut, status) {
  if (status === 'Absent' || status === 'Leave') {
    return { hours: 0, overtime: 0 };
  }
  if (!checkIn || !checkOut) {
    if (status === 'Half Day') return { hours: 4, overtime: 0 };
    if (status === 'Present' || status === 'Late') return { hours: STANDARD_HOURS, overtime: 0 };
    return { hours: 0, overtime: 0 };
  }
  const [inH, inM] = String(checkIn).split(':').map(Number);
  const [outH, outM] = String(checkOut).split(':').map(Number);
  if ([inH, inM, outH, outM].some((n) => Number.isNaN(n))) {
    return { hours: 0, overtime: 0 };
  }
  const diffMins = outH * 60 + outM - (inH * 60 + inM);
  if (diffMins <= 0) return { hours: 0, overtime: 0 };
  const hours = Math.round((diffMins / 60) * 100) / 100;
  const overtime = Math.max(0, Math.round((hours - STANDARD_HOURS) * 100) / 100);
  return { hours, overtime };
}

function estimatePayForStatus(status, dailyWage) {
  const wage = Number(dailyWage) || 0;
  if (status === 'Present' || status === 'Late') return wage;
  if (status === 'Half Day') return wage * 0.5;
  return 0;
}

function styleHeaderRow(row, bgArgb = 'FF1E293B') {
  row.height = 24;
  row.eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bgArgb } };
    cell.alignment = { vertical: 'middle', horizontal: 'left' };
    cell.border = {
      bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  });
}

function buildWorkbook({ workers, attendance, advances, summaryMonth, summaryWeekStart }) {
  const wb = new ExcelJS.Workbook();
  wb.creator = `${COMPANY_NAME} (${COMPANY_OWNER})`;
  wb.created = new Date();
  wb.modified = new Date();

  const safeAdvances = Array.isArray(advances) ? advances : [];

  // Sheet 1: Workers
  const workersSheet = wb.addWorksheet('Workers', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  workersSheet.columns = [
    { header: 'Worker ID', key: 'id', width: 12 },
    { header: 'Name', key: 'name', width: 22 },
    { header: 'Role', key: 'role', width: 20 },
    { header: 'Shift', key: 'shift', width: 12 },
    { header: 'Phone', key: 'phone', width: 16 },
    { header: 'Daily Wage', key: 'dailyWage', width: 14 },
    { header: 'Status', key: 'status', width: 12 },
    { header: 'Joined Date', key: 'joinedDate', width: 14 },
  ];
  styleHeaderRow(workersSheet.getRow(1), 'FF1E293B');
  workers.forEach((w) => {
    const row = workersSheet.addRow({
      id: w.id,
      name: w.name,
      role: w.role || '',
      shift: w.shift || 'General',
      phone: w.phone || '',
      dailyWage: Number(w.dailyWage) || 0,
      status: w.status || 'Active',
      joinedDate: w.joinedDate || getTodayISO(),
    });
    row.getCell('dailyWage').numFmt = '#,##0.00';
    const statusCell = row.getCell('status');
    statusCell.font = {
      bold: true,
      color: { argb: w.status === 'Active' ? 'FF166534' : 'FF64748B' },
    };
  });

  // Sheet 2: Attendance
  const attendanceSheet = wb.addWorksheet('Attendance', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  attendanceSheet.columns = [
    { header: 'Date', key: 'date', width: 14 },
    { header: 'Worker ID', key: 'workerId', width: 12 },
    { header: 'Worker Name', key: 'workerName', width: 22 },
    { header: 'Shift', key: 'shift', width: 12 },
    { header: 'Status', key: 'status', width: 13 },
    { header: 'Check In', key: 'checkIn', width: 11 },
    { header: 'Check Out', key: 'checkOut', width: 11 },
    { header: 'Hours', key: 'hours', width: 10 },
    { header: 'Overtime (hrs)', key: 'overtime', width: 14 },
    { header: 'Notes', key: 'notes', width: 28 },
    { header: 'Updated At', key: 'updatedAt', width: 22 },
  ];
  styleHeaderRow(attendanceSheet.getRow(1), 'FF312E81');

  const sortedAttendance = [...attendance].sort((a, b) => {
    if (a.date !== b.date) return b.date.localeCompare(a.date);
    return a.workerId.localeCompare(b.workerId);
  });

  sortedAttendance.forEach((rec) => {
    const row = attendanceSheet.addRow({
      date: rec.date,
      workerId: rec.workerId,
      workerName: rec.workerName,
      shift: rec.shift || 'General',
      status: rec.status,
      checkIn: rec.checkIn || '',
      checkOut: rec.checkOut || '',
      hours: Number(rec.hours) || 0,
      overtime: Number(rec.overtime) || 0,
      notes: rec.notes || '',
      updatedAt: rec.updatedAt || '',
    });
    const style = STATUS_STYLES[rec.status];
    if (style) {
      const cell = row.getCell('status');
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: style.fill } };
      cell.font = { bold: true, color: { argb: style.font } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
    }
    row.getCell('hours').numFmt = '0.00';
    row.getCell('overtime').numFmt = '0.00';
  });

  // Sheet 3: Advances (prior salary advances taken by workers)
  const advancesSheet = wb.addWorksheet('Advances', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });
  advancesSheet.columns = [
    { header: 'Advance ID', key: 'id', width: 14 },
    { header: 'Date', key: 'date', width: 14 },
    { header: 'Worker ID', key: 'workerId', width: 12 },
    { header: 'Worker Name', key: 'workerName', width: 22 },
    { header: 'Amount', key: 'amount', width: 14 },
    { header: 'Reason / Notes', key: 'notes', width: 32 },
    { header: 'Created At', key: 'createdAt', width: 22 },
  ];
  styleHeaderRow(advancesSheet.getRow(1), 'FFB45309');

  const sortedAdvances = [...safeAdvances].sort((a, b) => {
    if (a.date !== b.date) return b.date.localeCompare(a.date);
    return String(b.id).localeCompare(String(a.id));
  });
  sortedAdvances.forEach((adv) => {
    const row = advancesSheet.addRow({
      id: adv.id,
      date: adv.date,
      workerId: adv.workerId,
      workerName: adv.workerName,
      amount: Number(adv.amount) || 0,
      notes: adv.notes || '',
      createdAt: adv.createdAt || '',
    });
    row.getCell('amount').numFmt = '#,##0.00';
    row.getCell('amount').font = { bold: true, color: { argb: 'FFB45309' } };
  });

  // Sheet 4: Weekly Summary (with Advance deduction -> Net Salary)
  const weekly = computeWeeklySummary(
    workers,
    attendance,
    safeAdvances,
    summaryWeekStart || getTodayISO()
  );
  const weeklySheet = wb.addWorksheet('Weekly Summary', {
    views: [{ state: 'frozen', ySplit: 2 }],
  });
  weeklySheet.columns = [
    { header: 'Worker ID', key: 'workerId', width: 12 },
    { header: 'Name', key: 'name', width: 22 },
    { header: 'Shift', key: 'shift', width: 11 },
    { header: 'Mon', key: 'd0', width: 8 },
    { header: 'Tue', key: 'd1', width: 8 },
    { header: 'Wed', key: 'd2', width: 8 },
    { header: 'Thu', key: 'd3', width: 8 },
    { header: 'Fri', key: 'd4', width: 8 },
    { header: 'Sat', key: 'd5', width: 8 },
    { header: 'Sun', key: 'd6', width: 8 },
    { header: 'Present', key: 'present', width: 9 },
    { header: 'Absent', key: 'absent', width: 9 },
    { header: 'Hours', key: 'totalHours', width: 9 },
    { header: 'OT (hrs)', key: 'overtime', width: 9 },
    { header: 'Gross Pay', key: 'weeklyPay', width: 13 },
    { header: 'Advance', key: 'advance', width: 13 },
    { header: 'Net Payable', key: 'netPay', width: 14 },
  ];
  weeklySheet.spliceRows(1, 0, [
    `${COMPANY_NAME} (Owner: ${COMPANY_OWNER}) — Weekly Salary (${weekly.weekStart} to ${weekly.weekEnd})`,
  ]);
  weeklySheet.mergeCells('A1:Q1');
  const wTitle = weeklySheet.getCell('A1');
  wTitle.font = { bold: true, size: 12, color: { argb: 'FF0F172A' } };
  wTitle.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDBEAFE' } };
  wTitle.alignment = { vertical: 'middle', horizontal: 'left' };
  weeklySheet.getRow(1).height = 28;
  styleHeaderRow(weeklySheet.getRow(2), 'FF1D4ED8');

  const shortLabel = {
    Present: 'P',
    Absent: 'A',
    Late: 'L',
    'Half Day': 'HD',
    Leave: 'LV',
  };

  weekly.workers.forEach((s) => {
    const rowData = {
      workerId: s.workerId,
      name: s.name,
      shift: s.shift,
      present: s.present + s.late,
      absent: s.absent,
      totalHours: s.totalHours,
      overtime: s.overtime,
      weeklyPay: s.weeklyPay,
      advance: s.advance,
      netPay: s.netPay,
    };
    s.days.forEach((d, idx) => {
      rowData[`d${idx}`] = d.status ? shortLabel[d.status] || d.status : '-';
    });
    const row = weeklySheet.addRow(rowData);
    s.days.forEach((d, idx) => {
      const style = STATUS_STYLES[d.status];
      const cell = row.getCell(`d${idx}`);
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      if (style) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: style.fill } };
        cell.font = { bold: true, color: { argb: style.font } };
      }
    });
    row.getCell('totalHours').numFmt = '0.00';
    row.getCell('overtime').numFmt = '0.00';
    row.getCell('weeklyPay').numFmt = '#,##0.00';
    row.getCell('advance').numFmt = '#,##0.00';
    row.getCell('advance').font = { color: { argb: 'FFB45309' } };
    row.getCell('netPay').numFmt = '#,##0.00';
    row.getCell('netPay').font = { bold: true, color: { argb: 'FF1E3A8A' } };
  });

  // Sheet 5: Monthly Summary
  const month = summaryMonth || getCurrentMonthISO();
  const summarySheet = wb.addWorksheet('Monthly Summary', {
    views: [{ state: 'frozen', ySplit: 2 }],
  });
  summarySheet.columns = [
    { header: 'Worker ID', key: 'workerId', width: 12 },
    { header: 'Name', key: 'name', width: 22 },
    { header: 'Shift', key: 'shift', width: 12 },
    { header: 'Present', key: 'present', width: 10 },
    { header: 'Late', key: 'late', width: 8 },
    { header: 'Half Day', key: 'halfDay', width: 10 },
    { header: 'Leave', key: 'leave', width: 8 },
    { header: 'Absent', key: 'absent', width: 9 },
    { header: 'Attendance %', key: 'attendanceRate', width: 13 },
    { header: 'Total Hours', key: 'totalHours', width: 11 },
    { header: 'OT (hrs)', key: 'overtime', width: 10 },
    { header: 'Gross Salary', key: 'estimatedPay', width: 14 },
    { header: 'Advance', key: 'advance', width: 13 },
    { header: 'Net Payable', key: 'netPay', width: 14 },
  ];

  summarySheet.spliceRows(1, 0, [
    `${COMPANY_NAME} (Owner: ${COMPANY_OWNER}) — Monthly Summary (${month})`,
  ]);
  summarySheet.mergeCells('A1:N1');
  const titleCell = summarySheet.getCell('A1');
  titleCell.font = { bold: true, size: 12, color: { argb: 'FF0F172A' } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left' };
  summarySheet.getRow(1).height = 28;
  styleHeaderRow(summarySheet.getRow(2), 'FF0F766E');

  const summaryRows = computeMonthlySummary(workers, attendance, safeAdvances, month).workers;
  summaryRows.forEach((s) => {
    const row = summarySheet.addRow({
      workerId: s.workerId,
      name: s.name,
      shift: s.shift,
      present: s.present,
      late: s.late,
      halfDay: s.halfDay,
      leave: s.leave,
      absent: s.absent,
      attendanceRate: s.attendanceRate / 100,
      totalHours: s.totalHours,
      overtime: s.overtime,
      estimatedPay: s.estimatedPay,
      advance: s.advance,
      netPay: s.netPay,
    });
    row.getCell('attendanceRate').numFmt = '0.0%';
    row.getCell('totalHours').numFmt = '0.00';
    row.getCell('overtime').numFmt = '0.00';
    row.getCell('estimatedPay').numFmt = '#,##0.00';
    row.getCell('advance').numFmt = '#,##0.00';
    row.getCell('advance').font = { color: { argb: 'FFB45309' } };
    row.getCell('netPay').numFmt = '#,##0.00';
    row.getCell('netPay').font = { bold: true, color: { argb: 'FF1E3A8A' } };
  });

  return wb;
}

function cellToString(val) {
  if (val === null || val === undefined) return '';
  if (typeof val === 'object') {
    if (val.text !== undefined) return String(val.text);
    if (val.result !== undefined) return String(val.result);
    if (val instanceof Date) return val.toISOString().slice(0, 10);
  }
  return String(val).trim();
}

function getHeaderIndexMap(headerRow) {
  const map = new Map();
  headerRow.eachCell((cell, colNumber) => {
    const key = cellToString(cell.value).toLowerCase();
    if (key) map.set(key, colNumber);
  });
  return map;
}

async function readDatabaseUnsafe() {
  if (!fs.existsSync(EXCEL_PATH)) {
    return null;
  }
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(EXCEL_PATH);

  const workers = [];
  const workersSheet = wb.getWorksheet('Workers');
  if (workersSheet && workersSheet.rowCount >= 1) {
    const hMap = getHeaderIndexMap(workersSheet.getRow(1));
    const col = (name, fallback) => hMap.get(name.toLowerCase()) || fallback;

    workersSheet.eachRow((row, rowNumber) => {
      if (rowNumber === 1) return;
      const id = cellToString(row.getCell(col('worker id', 1)).value);
      const name = cellToString(row.getCell(col('name', 2)).value);
      if (!id && !name) return;
      const shiftCol = hMap.get('shift');
      workers.push({
        id,
        name,
        role: cellToString(row.getCell(col('role', 3)).value),
        shift: shiftCol ? cellToString(row.getCell(shiftCol).value) || 'General' : 'General',
        phone: cellToString(row.getCell(col('phone', 5)).value),
        dailyWage: Number(row.getCell(col('daily wage', 6)).value) || 0,
        status: cellToString(row.getCell(col('status', 7)).value) || 'Active',
        joinedDate: cellToString(row.getCell(col('joined date', 8)).value) || getTodayISO(),
      });
    });
  }

  const attendance = [];
  const attendanceSheet = wb.getWorksheet('Attendance');
  if (attendanceSheet && attendanceSheet.rowCount >= 1) {
    const hMap = getHeaderIndexMap(attendanceSheet.getRow(1));
    const col = (name, fallback) => hMap.get(name.toLowerCase()) || fallback;

    attendanceSheet.eachRow((row, rowNumber) => {
      if (rowNumber === 1) return;
      const date = cellToString(row.getCell(col('date', 1)).value);
      const workerId = cellToString(row.getCell(col('worker id', 2)).value);
      if (!date || !workerId) return;
      const shiftCol = hMap.get('shift');
      attendance.push({
        date,
        workerId,
        workerName: cellToString(row.getCell(col('worker name', 3)).value),
        shift: shiftCol ? cellToString(row.getCell(shiftCol).value) || 'General' : 'General',
        status: cellToString(row.getCell(col('status', 5)).value),
        checkIn: cellToString(row.getCell(col('check in', 6)).value),
        checkOut: cellToString(row.getCell(col('check out', 7)).value),
        hours: Number(row.getCell(col('hours', 8)).value) || 0,
        overtime: Number(row.getCell(col('overtime (hrs)', 9)).value) || 0,
        notes: cellToString(row.getCell(col('notes', 10)).value),
        updatedAt: cellToString(row.getCell(col('updated at', 11)).value),
      });
    });
  }

  const advances = [];
  const advancesSheet = wb.getWorksheet('Advances');
  if (advancesSheet && advancesSheet.rowCount >= 1) {
    const hMap = getHeaderIndexMap(advancesSheet.getRow(1));
    const col = (name, fallback) => hMap.get(name.toLowerCase()) || fallback;

    advancesSheet.eachRow((row, rowNumber) => {
      if (rowNumber === 1) return;
      const id = cellToString(row.getCell(col('advance id', 1)).value);
      const workerId = cellToString(row.getCell(col('worker id', 3)).value);
      if (!id && !workerId) return;
      advances.push({
        id,
        date: cellToString(row.getCell(col('date', 2)).value),
        workerId,
        workerName: cellToString(row.getCell(col('worker name', 4)).value),
        amount: Number(row.getCell(col('amount', 5)).value) || 0,
        notes: cellToString(row.getCell(col('reason / notes', 6)).value),
        createdAt: cellToString(row.getCell(col('created at', 7)).value),
      });
    });
  }

  return { workers, attendance, advances };
}

async function writeDatabaseUnsafe(data, summaryMonth, summaryWeekStart) {
  fs.mkdirSync(DATA_DIR, { recursive: true });
  const wb = buildWorkbook({
    workers: data.workers,
    attendance: data.attendance,
    advances: data.advances || [],
    summaryMonth: summaryMonth || getCurrentMonthISO(),
    summaryWeekStart: summaryWeekStart || getTodayISO(),
  });
  await wb.xlsx.writeFile(TEMP_PATH);
  fs.renameSync(TEMP_PATH, EXCEL_PATH);
}

export async function ensureInitialized() {
  return withWriteLock(async () => {
    fs.mkdirSync(DATA_DIR, { recursive: true });
    if (!fs.existsSync(EXCEL_PATH)) {
      await writeDatabaseUnsafe(
        { workers: SEED_WORKERS, attendance: [], advances: [] },
        getCurrentMonthISO(),
        getTodayISO()
      );
    }
  });
}

export async function readDatabase() {
  await ensureInitialized();
  const db = await readDatabaseUnsafe();
  return db || { workers: [], attendance: [], advances: [] };
}

export async function addWorker(payload) {
  return withWriteLock(async () => {
    const db = (await readDatabaseUnsafe()) || { workers: [], attendance: [], advances: [] };
    const maxNum = db.workers.reduce((acc, w) => {
      const m = String(w.id).match(/^W(\d+)$/i);
      return m ? Math.max(acc, Number(m[1])) : acc;
    }, 0);
    const id = payload.id?.trim() || `W${String(maxNum + 1).padStart(3, '0')}`;
    if (db.workers.some((w) => w.id.toLowerCase() === id.toLowerCase())) {
      const err = new Error(`Worker ID "${id}" already exists.`);
      err.status = 409;
      throw err;
    }
    const worker = {
      id,
      name: String(payload.name || '').trim(),
      role: String(payload.role || '').trim(),
      shift: String(payload.shift || '').trim() || 'General',
      phone: String(payload.phone || '').trim(),
      dailyWage: Number(payload.dailyWage) || 0,
      status: payload.status === 'Inactive' ? 'Inactive' : 'Active',
      joinedDate: payload.joinedDate || getTodayISO(),
    };
    if (!worker.name) {
      const err = new Error('Worker name is required.');
      err.status = 400;
      throw err;
    }
    db.workers.push(worker);
    await writeDatabaseUnsafe(db, getCurrentMonthISO(), getTodayISO());
    return worker;
  });
}

export async function updateWorker(id, payload) {
  return withWriteLock(async () => {
    const db = (await readDatabaseUnsafe()) || { workers: [], attendance: [], advances: [] };
    const idx = db.workers.findIndex((w) => w.id.toLowerCase() === id.toLowerCase());
    if (idx === -1) {
      const err = new Error('Worker not found.');
      err.status = 404;
      throw err;
    }
    const current = db.workers[idx];
    const updated = {
      ...current,
      name: payload.name !== undefined ? String(payload.name).trim() : current.name,
      role: payload.role !== undefined ? String(payload.role).trim() : current.role,
      shift:
        payload.shift !== undefined
          ? String(payload.shift).trim() || 'General'
          : current.shift || 'General',
      phone: payload.phone !== undefined ? String(payload.phone).trim() : current.phone,
      dailyWage:
        payload.dailyWage !== undefined ? Number(payload.dailyWage) || 0 : current.dailyWage,
      status:
        payload.status !== undefined
          ? payload.status === 'Inactive'
            ? 'Inactive'
            : 'Active'
          : current.status,
      joinedDate: payload.joinedDate !== undefined ? payload.joinedDate : current.joinedDate,
    };
    if (!updated.name) {
      const err = new Error('Worker name is required.');
      err.status = 400;
      throw err;
    }
    db.workers[idx] = updated;
    await writeDatabaseUnsafe(db, getCurrentMonthISO(), getTodayISO());
    return updated;
  });
}

export async function deleteWorker(id) {
  return withWriteLock(async () => {
    const db = (await readDatabaseUnsafe()) || { workers: [], attendance: [], advances: [] };
    const idx = db.workers.findIndex((w) => w.id.toLowerCase() === id.toLowerCase());
    if (idx === -1) {
      const err = new Error('Worker not found.');
      err.status = 404;
      throw err;
    }
    const [removed] = db.workers.splice(idx, 1);
    await writeDatabaseUnsafe(db, getCurrentMonthISO(), getTodayISO());
    return removed;
  });
}

export async function addAdvance(payload) {
  return withWriteLock(async () => {
    const db = (await readDatabaseUnsafe()) || { workers: [], attendance: [], advances: [] };
    const worker = db.workers.find((w) => w.id === payload.workerId);
    if (!worker) {
      const err = new Error('Please select a valid worker.');
      err.status = 400;
      throw err;
    }
    const amount = Number(payload.amount);
    if (!amount || amount <= 0) {
      const err = new Error('Advance amount must be greater than 0.');
      err.status = 400;
      throw err;
    }
    const date = /^\d{4}-\d{2}-\d{2}$/.test(String(payload.date || ''))
      ? String(payload.date)
      : getTodayISO();

    const maxNum = db.advances.reduce((acc, a) => {
      const m = String(a.id).match(/^ADV(\d+)$/i);
      return m ? Math.max(acc, Number(m[1])) : acc;
    }, 0);

    const advance = {
      id: `ADV${String(maxNum + 1).padStart(3, '0')}`,
      date,
      workerId: worker.id,
      workerName: worker.name,
      amount: Math.round(amount * 100) / 100,
      notes: String(payload.notes || '').trim(),
      createdAt: new Date().toISOString().replace('T', ' ').slice(0, 19),
    };

    db.advances.push(advance);
    await writeDatabaseUnsafe(db, date.slice(0, 7), date);
    return advance;
  });
}

export async function deleteAdvance(id) {
  return withWriteLock(async () => {
    const db = (await readDatabaseUnsafe()) || { workers: [], attendance: [], advances: [] };
    const idx = db.advances.findIndex((a) => a.id.toLowerCase() === id.toLowerCase());
    if (idx === -1) {
      const err = new Error('Advance record not found.');
      err.status = 404;
      throw err;
    }
    const [removed] = db.advances.splice(idx, 1);
    await writeDatabaseUnsafe(db, getCurrentMonthISO(), getTodayISO());
    return removed;
  });
}

export async function saveAttendanceBulk(date, records) {
  return withWriteLock(async () => {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date))) {
      const err = new Error('Valid date (YYYY-MM-DD) is required.');
      err.status = 400;
      throw err;
    }
    if (!Array.isArray(records) || records.length === 0) {
      const err = new Error('At least one attendance record is required.');
      err.status = 400;
      throw err;
    }

    const db = (await readDatabaseUnsafe()) || { workers: [], attendance: [], advances: [] };
    const workerMap = new Map(db.workers.map((w) => [w.id, w]));
    const nowStamp = new Date().toISOString().replace('T', ' ').slice(0, 19);

    const recordMap = new Map(
      db.attendance.map((r) => [`${r.date}__${r.workerId}`, r])
    );

    const saved = [];
    for (const item of records) {
      const worker = workerMap.get(item.workerId);
      if (!worker) continue;
      if (!item.status || !VALID_STATUSES.includes(item.status)) continue;

      const checkIn =
        item.status === 'Absent' || item.status === 'Leave'
          ? ''
          : String(item.checkIn || '').trim();
      const checkOut =
        item.status === 'Absent' || item.status === 'Leave'
          ? ''
          : String(item.checkOut || '').trim();
      const { hours, overtime } = calculateHours(checkIn, checkOut, item.status);

      const entry = {
        date,
        workerId: worker.id,
        workerName: worker.name,
        shift: String(item.shift || worker.shift || 'General').trim(),
        status: item.status,
        checkIn,
        checkOut,
        hours,
        overtime,
        notes: String(item.notes || '').trim(),
        updatedAt: nowStamp,
      };
      recordMap.set(`${date}__${worker.id}`, entry);
      saved.push(entry);
    }

    db.attendance = Array.from(recordMap.values());
    await writeDatabaseUnsafe(db, date.slice(0, 7), date);
    return saved;
  });
}

export function computeWeeklySummary(workers, attendance, advancesOrDate, maybeDate) {
  // Support both computeWeeklySummary(w, a, adv, date) and legacy (w, a, date)
  const advances = Array.isArray(advancesOrDate) ? advancesOrDate : [];
  const dateOrWeekStart = Array.isArray(advancesOrDate) ? maybeDate : advancesOrDate;

  const { weekStart, weekEnd, days } = getWeekRange(dateOrWeekStart);
  const dateSet = new Set(days.map((d) => d.date));
  const weekRecords = attendance.filter((r) => dateSet.has(r.date));
  const weekAdvances = advances.filter((a) => dateSet.has(a.date));
  const recordedDates = new Set(weekRecords.map((r) => r.date));

  const workerSummaries = workers.map((w) => {
    const recByDate = new Map(
      weekRecords.filter((r) => r.workerId === w.id).map((r) => [r.date, r])
    );
    const workerAdvance = weekAdvances
      .filter((a) => a.workerId === w.id)
      .reduce((sum, a) => sum + (Number(a.amount) || 0), 0);

    let present = 0;
    let late = 0;
    let halfDay = 0;
    let leave = 0;
    let absent = 0;
    let totalHours = 0;
    let overtime = 0;
    let weeklyPay = 0;

    const dayCells = days.map((d) => {
      const rec = recByDate.get(d.date);
      if (rec) {
        if (rec.status === 'Present') present++;
        else if (rec.status === 'Late') late++;
        else if (rec.status === 'Half Day') halfDay++;
        else if (rec.status === 'Leave') leave++;
        else if (rec.status === 'Absent') absent++;

        totalHours += Number(rec.hours) || 0;
        overtime += Number(rec.overtime) || 0;
        weeklyPay += estimatePayForStatus(rec.status, w.dailyWage);
      }
      return {
        date: d.date,
        label: d.label,
        status: rec?.status || '',
        hours: rec?.hours || 0,
      };
    });

    const totalMarked = present + late + halfDay + leave + absent;
    const weightedPresent = present + late + halfDay * 0.5;
    const attendanceRate =
      totalMarked > 0 ? Math.round((weightedPresent / totalMarked) * 1000) / 10 : 0;

    const roundedPay = Math.round(weeklyPay * 100) / 100;
    const roundedAdv = Math.round(workerAdvance * 100) / 100;
    const netPay = Math.round((roundedPay - roundedAdv) * 100) / 100;

    return {
      workerId: w.id,
      name: w.name,
      role: w.role,
      shift: w.shift || 'General',
      status: w.status,
      dailyWage: Number(w.dailyWage) || 0,
      days: dayCells,
      present,
      late,
      halfDay,
      leave,
      absent,
      totalMarked,
      attendanceRate,
      totalHours: Math.round(totalHours * 100) / 100,
      overtime: Math.round(overtime * 100) / 100,
      weeklyPay: roundedPay,
      advance: roundedAdv,
      netPay,
    };
  });

  const totals = workerSummaries.reduce(
    (acc, s) => ({
      present: acc.present + s.present,
      late: acc.late + s.late,
      halfDay: acc.halfDay + s.halfDay,
      leave: acc.leave + s.leave,
      absent: acc.absent + s.absent,
      totalHours: Math.round((acc.totalHours + s.totalHours) * 100) / 100,
      overtime: Math.round((acc.overtime + s.overtime) * 100) / 100,
      weeklyPay: Math.round((acc.weeklyPay + s.weeklyPay) * 100) / 100,
      advance: Math.round((acc.advance + s.advance) * 100) / 100,
      netPay: Math.round((acc.netPay + s.netPay) * 100) / 100,
    }),
    {
      present: 0,
      late: 0,
      halfDay: 0,
      leave: 0,
      absent: 0,
      totalHours: 0,
      overtime: 0,
      weeklyPay: 0,
      advance: 0,
      netPay: 0,
    }
  );

  return {
    weekStart,
    weekEnd,
    days,
    daysRecorded: recordedDates.size,
    totals,
    workers: workerSummaries,
  };
}

export function computeMonthlySummary(workers, attendance, advancesOrMonth, maybeMonth) {
  // Support both (w, a, adv, month) and legacy (w, a, month)
  const advances = Array.isArray(advancesOrMonth) ? advancesOrMonth : [];
  const month = Array.isArray(advancesOrMonth) ? maybeMonth : advancesOrMonth;

  const monthRecords = attendance.filter((r) => String(r.date).startsWith(month));
  const monthAdvances = advances.filter((a) => String(a.date).startsWith(month));
  const dailyMap = new Map();

  const workerSummaries = workers.map((w) => {
    const recs = monthRecords.filter((r) => r.workerId === w.id);
    const workerAdvance = monthAdvances
      .filter((a) => a.workerId === w.id)
      .reduce((sum, a) => sum + (Number(a.amount) || 0), 0);

    let present = 0;
    let late = 0;
    let halfDay = 0;
    let leave = 0;
    let absent = 0;
    let totalHours = 0;
    let overtime = 0;
    let estimatedPay = 0;

    for (const r of recs) {
      if (r.status === 'Present') present++;
      else if (r.status === 'Late') late++;
      else if (r.status === 'Half Day') halfDay++;
      else if (r.status === 'Leave') leave++;
      else if (r.status === 'Absent') absent++;

      totalHours += Number(r.hours) || 0;
      overtime += Number(r.overtime) || 0;
      estimatedPay += estimatePayForStatus(r.status, w.dailyWage);

      if (!dailyMap.has(r.date)) {
        dailyMap.set(r.date, {
          date: r.date,
          present: 0,
          late: 0,
          halfDay: 0,
          leave: 0,
          absent: 0,
          total: 0,
        });
      }
      const d = dailyMap.get(r.date);
      d.total++;
      if (r.status === 'Present') d.present++;
      else if (r.status === 'Late') d.late++;
      else if (r.status === 'Half Day') d.halfDay++;
      else if (r.status === 'Leave') d.leave++;
      else if (r.status === 'Absent') d.absent++;
    }

    const totalMarked = present + late + halfDay + leave + absent;
    const weightedPresent = present + late + halfDay * 0.5;
    const attendanceRate =
      totalMarked > 0 ? Math.round((weightedPresent / totalMarked) * 1000) / 10 : 0;

    const roundedPay = Math.round(estimatedPay * 100) / 100;
    const roundedAdv = Math.round(workerAdvance * 100) / 100;
    const netPay = Math.round((roundedPay - roundedAdv) * 100) / 100;

    return {
      workerId: w.id,
      name: w.name,
      role: w.role,
      shift: w.shift || 'General',
      status: w.status,
      dailyWage: Number(w.dailyWage) || 0,
      present,
      late,
      halfDay,
      leave,
      absent,
      totalMarked,
      attendanceRate,
      totalHours: Math.round(totalHours * 100) / 100,
      overtime: Math.round(overtime * 100) / 100,
      estimatedPay: roundedPay,
      advance: roundedAdv,
      netPay,
    };
  });

  const totals = workerSummaries.reduce(
    (acc, s) => ({
      present: acc.present + s.present,
      late: acc.late + s.late,
      halfDay: acc.halfDay + s.halfDay,
      leave: acc.leave + s.leave,
      absent: acc.absent + s.absent,
      totalHours: Math.round((acc.totalHours + s.totalHours) * 100) / 100,
      overtime: Math.round((acc.overtime + s.overtime) * 100) / 100,
      estimatedPay: Math.round((acc.estimatedPay + s.estimatedPay) * 100) / 100,
      advance: Math.round((acc.advance + s.advance) * 100) / 100,
      netPay: Math.round((acc.netPay + s.netPay) * 100) / 100,
    }),
    {
      present: 0,
      late: 0,
      halfDay: 0,
      leave: 0,
      absent: 0,
      totalHours: 0,
      overtime: 0,
      estimatedPay: 0,
      advance: 0,
      netPay: 0,
    }
  );

  const daily = Array.from(dailyMap.values()).sort((a, b) => a.date.localeCompare(b.date));

  return {
    month,
    daysRecorded: daily.length,
    totals,
    workers: workerSummaries,
    daily,
  };
}
