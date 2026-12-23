/**
 * AttendSheet — Google Apps Script Sync Receiver
 *
 * Setup (2 minutes):
 * 1. Open your Google Sheet -> Extensions -> Apps Script
 * 2. Delete the default code and paste this entire file
 * 3. Click Deploy -> New deployment -> Select type: Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Copy the Web app URL and paste it in AttendSheet -> Settings -> Google Sheets Sync
 */

function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1. Workers sheet
    var workersSheet = getOrCreateSheet(ss, 'Workers');
    workersSheet.clearContents();
    workersSheet.appendRow([
      'Worker ID',
      'Name',
      'Role',
      'Shift',
      'Phone',
      'Daily Wage',
      'Status',
      'Joined Date',
    ]);
    (payload.workers || []).forEach(function (w) {
      workersSheet.appendRow([
        w.id || '',
        w.name || '',
        w.role || '',
        w.shift || '',
        w.phone || '',
        w.dailyWage || 0,
        w.status || 'Active',
        w.joinedDate || '',
      ]);
    });

    // 2. Attendance sheet
    var attendanceSheet = getOrCreateSheet(ss, 'Attendance');
    attendanceSheet.clearContents();
    attendanceSheet.appendRow([
      'Date',
      'Worker ID',
      'Worker Name',
      'Shift',
      'Status',
      'Check In',
      'Check Out',
      'Hours',
      'Overtime (hrs)',
      'Notes',
      'Updated At',
    ]);
    (payload.attendance || []).forEach(function (r) {
      attendanceSheet.appendRow([
        r.date || '',
        r.workerId || '',
        r.workerName || '',
        r.shift || '',
        r.status || '',
        r.checkIn || '',
        r.checkOut || '',
        r.hours || 0,
        r.overtime || 0,
        r.notes || '',
        r.updatedAt || '',
      ]);
    });

    // 3. Weekly Summary sheet
    var weeklySheet = getOrCreateSheet(ss, 'Weekly Summary');
    weeklySheet.clearContents();
    weeklySheet.appendRow([
      'Weekly Salary Summary - ' + (payload.weekStart || '') + ' to ' + (payload.weekEnd || ''),
    ]);
    weeklySheet.appendRow([
      'Worker ID',
      'Name',
      'Shift',
      'Present',
      'Late',
      'Half Day',
      'Leave',
      'Absent',
      'Hours',
      'Overtime (hrs)',
      'Weekly Salary',
    ]);
    (payload.weeklySummary || []).forEach(function (s) {
      weeklySheet.appendRow([
        s.workerId || '',
        s.name || '',
        s.shift || '',
        s.present || 0,
        s.late || 0,
        s.halfDay || 0,
        s.leave || 0,
        s.absent || 0,
        s.totalHours || 0,
        s.overtime || 0,
        s.weeklyPay || 0,
      ]);
    });

    // 4. Monthly Summary sheet
    var summarySheet = getOrCreateSheet(ss, 'Monthly Summary');
    summarySheet.clearContents();
    summarySheet.appendRow(['Monthly Attendance Summary - ' + (payload.month || '')]);
    summarySheet.appendRow([
      'Worker ID',
      'Name',
      'Shift',
      'Present',
      'Late',
      'Half Day',
      'Leave',
      'Absent',
      'Attendance %',
      'Total Hours',
      'Overtime (hrs)',
      'Monthly Salary',
    ]);
    (payload.summary || []).forEach(function (s) {
      summarySheet.appendRow([
        s.workerId || '',
        s.name || '',
        s.shift || '',
        s.present || 0,
        s.late || 0,
        s.halfDay || 0,
        s.leave || 0,
        s.absent || 0,
        (s.attendanceRate || 0) + '%',
        s.totalHours || 0,
        s.overtime || 0,
        s.estimatedPay || 0,
      ]);
    });

    return ContentService.createTextOutput(
      JSON.stringify({ ok: true, syncedAt: new Date().toISOString() })
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ ok: false, error: String(err) })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

function getOrCreateSheet(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}
