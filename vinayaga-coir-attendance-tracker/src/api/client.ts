import {
  AdminInfo,
  AdvanceRecord,
  AppSettings,
  AttendanceEntry,
  HealthInfo,
  MonthlySummaryResponse,
  WeeklySummaryResponse,
  Worker,
} from '../types';

const TOKEN_KEY = 'attendsheet_admin_token';

export function getStoredToken() {
  return localStorage.getItem(TOKEN_KEY) || '';
}

export function setStoredToken(token: string) {
  if (token) localStorage.setItem(TOKEN_KEY, token);
  else localStorage.removeItem(TOKEN_KEY);
}

let unauthorizedHandler: (() => void) | null = null;
export function onUnauthorized(cb: () => void) {
  unauthorizedHandler = cb;
}

async function request<T>(
  url: string,
  options?: RequestInit,
  skipAuthRedirect = false
): Promise<T> {
  const token = getStoredToken();
  const res = await fetch(url, {
    headers: {
      'Content-Type': 'application/json',
      ...(token ? { Authorization: `Bearer ${token}` } : {}),
      ...(options?.headers || {}),
    },
    ...options,
  });

  if (res.status === 401 && !skipAuthRedirect) {
    setStoredToken('');
    unauthorizedHandler?.();
    throw new Error('Session expired. Please log in again.');
  }

  if (!res.ok) {
    let message = `Request failed (${res.status})`;
    try {
      const data = await res.json();
      if (data?.error) message = data.error;
    } catch {
      // ignore json parse error
    }
    throw new Error(message);
  }
  return res.json();
}

export const api = {
  getHealth: () => request<HealthInfo>('/api/health', undefined, true),

  // Auth
  login: async (username: string, password: string) => {
    const res = await request<{
      token: string;
      expiresAt: number;
      admin: AdminInfo;
    }>(
      '/api/auth/login',
      {
        method: 'POST',
        body: JSON.stringify({ username, password }),
      },
      true
    );
    setStoredToken(res.token);
    return res;
  },
  logout: async () => {
    try {
      await request('/api/auth/logout', { method: 'POST' }, true);
    } finally {
      setStoredToken('');
    }
  },
  me: () => request<{ admin: AdminInfo }>('/api/auth/me', undefined, true),
  changePassword: (currentPassword: string, newPassword: string) =>
    request<{ ok: boolean; admin: AdminInfo }>('/api/auth/change-password', {
      method: 'POST',
      body: JSON.stringify({ currentPassword, newPassword }),
    }),

  // Workers
  getWorkers: () => request<{ workers: Worker[] }>('/api/workers'),
  addWorker: (payload: Partial<Worker>) =>
    request<{ worker: Worker }>('/api/workers', {
      method: 'POST',
      body: JSON.stringify(payload),
    }),
  updateWorker: (id: string, payload: Partial<Worker>) =>
    request<{ worker: Worker }>(`/api/workers/${encodeURIComponent(id)}`, {
      method: 'PUT',
      body: JSON.stringify(payload),
    }),
  deleteWorker: (id: string) =>
    request<{ worker: Worker }>(`/api/workers/${encodeURIComponent(id)}`, {
      method: 'DELETE',
    }),

  // Advances
  getAdvances: () => request<{ advances: AdvanceRecord[] }>('/api/advances'),
  addAdvance: (payload: {
    workerId: string;
    date: string;
    amount: number;
    notes: string;
  }) =>
    request<{ advance: AdvanceRecord }>('/api/advances', {
      method: 'POST',
      body: JSON.stringify(payload),
    }),
  deleteAdvance: (id: string) =>
    request<{ advance: AdvanceRecord }>(
      `/api/advances/${encodeURIComponent(id)}`,
      { method: 'DELETE' }
    ),

  // Attendance
  getAttendance: (date: string) =>
    request<{ date: string; entries: AttendanceEntry[] }>(
      `/api/attendance?date=${encodeURIComponent(date)}`
    ),
  saveAttendanceBulk: (
    date: string,
    records: Array<{
      workerId: string;
      status: string;
      shift?: string;
      checkIn: string;
      checkOut: string;
      notes: string;
    }>
  ) =>
    request<{ date: string; savedCount: number }>('/api/attendance/bulk', {
      method: 'POST',
      body: JSON.stringify({ date, records }),
    }),

  // Summaries
  getWeeklySummary: (weekStart: string) =>
    request<WeeklySummaryResponse>(
      `/api/summary/weekly?weekStart=${encodeURIComponent(weekStart)}`
    ),
  getSummary: (month: string) =>
    request<MonthlySummaryResponse>(
      `/api/summary?month=${encodeURIComponent(month)}`
    ),

  // Settings & Google Sheets Sync
  getSettings: () => request<{ settings: AppSettings }>('/api/settings'),
  saveSettings: (payload: { googleSheetsUrl?: string; autoSync?: boolean }) =>
    request<{ settings: AppSettings }>('/api/settings', {
      method: 'PUT',
      body: JSON.stringify(payload),
    }),
  syncGoogleSheets: (month?: string) =>
    request<{
      ok: boolean;
      workersCount: number;
      attendanceCount: number;
      settings: AppSettings;
    }>('/api/sync/google-sheets', {
      method: 'POST',
      body: JSON.stringify({ month }),
    }),

  // Protected Excel file download
  downloadExcel: async () => {
    const token = getStoredToken();
    const res = await fetch('/api/export/excel', {
      headers: token ? { Authorization: `Bearer ${token}` } : {},
    });
    if (res.status === 401) {
      setStoredToken('');
      unauthorizedHandler?.();
      throw new Error('Session expired. Please log in again.');
    }
    if (!res.ok) throw new Error('Failed to download Excel file.');
    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'vinayaga-coir-attendance.xlsx';
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  },
};
