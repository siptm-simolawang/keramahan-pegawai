const SHEET_VOTES = 'Votes';
const SHEET_EMPLOYEES = 'Employees';

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'votes';
    if (action === 'votes') {
      const sheet = getOrCreateSheet_(SHEET_VOTES, [
        'id', 'dateKey', 'monthKey', 'role', 'raterId', 'deviceId',
        'targetEmpId', 'targetEmpName', 'clusterId', 'timestamp', 'clientVersion', 'updatedAt'
      ]);
      const values = sheet.getDataRange().getValues();
      const votes = [];
      if (values.length > 1) {
        const headers = values[0];
        for (let i = 1; i < values.length; i++) {
          const row = values[i];
          if (!row[0]) continue;
          const obj = {};
          for (let j = 0; j < headers.length; j++) obj[headers[j]] = row[j];
          votes.push(obj);
        }
      }
      return jsonOut_({ ok: true, votes: votes });
    }

    if (action === 'employees') {
      const sheet = getOrCreateSheet_(SHEET_EMPLOYEES, [
        'id', 'name', 'role', 'clusterId', 'username', 'clientVersion', 'updatedAt'
      ]);
      const values = sheet.getDataRange().getValues();
      const employees = [];
      if (values.length > 1) {
        for (let i = 1; i < values.length; i++) {
          const row = values[i];
          if (!row[0]) continue;
          employees.push({
            id: row[0], name: row[1], role: row[2], clusterId: row[3], username: row[4]
          });
        }
      }
      return jsonOut_({ ok: true, employees: employees });
    }

    return jsonOut_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const raw = (e && e.postData && e.postData.contents) || '{}';
    const payload = JSON.parse(raw);
    const action = payload.action || '';
    const clientVersion = payload.clientVersion || '';
    const nowIso = new Date().toISOString();

    if (action === 'vote') {
      const v = payload.vote || {};
      if (!v.id) return jsonOut_({ ok: false, error: 'Missing vote.id' });
      const sheet = getOrCreateSheet_(SHEET_VOTES, [
        'id', 'dateKey', 'monthKey', 'role', 'raterId', 'deviceId',
        'targetEmpId', 'targetEmpName', 'clusterId', 'timestamp', 'clientVersion', 'updatedAt'
      ]);
      upsertById_(sheet, v.id, [
        v.id, v.dateKey || '', v.monthKey || String(v.dateKey || '').slice(0, 7),
        v.role || '', v.raterId || '', v.deviceId || '', v.targetEmpId || '',
        v.targetEmpName || '', v.clusterId || '', v.timestamp || nowIso, clientVersion, nowIso
      ]);
      return jsonOut_({ ok: true, id: v.id });
    }

    if (action === 'deleteVote') {
      const id = payload.id || '';
      if (!id) return jsonOut_({ ok: false, error: 'Missing id' });
      const sheet = getOrCreateSheet_(SHEET_VOTES, [
        'id', 'dateKey', 'monthKey', 'role', 'raterId', 'deviceId',
        'targetEmpId', 'targetEmpName', 'clusterId', 'timestamp', 'clientVersion', 'updatedAt'
      ]);
      return jsonOut_({ ok: true, deleted: deleteById_(sheet, id), id: id });
    }

    if (action === 'syncEmployees') {
      const list = Array.isArray(payload.employees) ? payload.employees : [];
      const sheet = getOrCreateSheet_(SHEET_EMPLOYEES, [
        'id', 'name', 'role', 'clusterId', 'username', 'clientVersion', 'updatedAt'
      ]);
      sheet.clearContents();
      const headers = ['id', 'name', 'role', 'clusterId', 'username', 'clientVersion', 'updatedAt'];
      const rows = [headers];
      list.forEach(emp => {
        if (!emp || !emp.id) return;
        rows.push([emp.id, emp.name || '', emp.role || '', emp.clusterId || 'LK', emp.username || '', clientVersion, nowIso]);
      });
      sheet.getRange(1, 1, rows.length, headers.length).setValues(rows);
      return jsonOut_({ ok: true, count: rows.length - 1 });
    }

    return jsonOut_({ ok: false, error: 'Unsupported action: ' + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function getOrCreateSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function upsertById_(sheet, id, rowData) {
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(id)) {
        sheet.getRange(i + 2, 1, 1, rowData.length).setValues([rowData]);
        return;
      }
    }
  }
  sheet.appendRow(rowData);
}

function deleteById_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return false;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === String(id)) {
      sheet.deleteRow(i + 2);
      return true;
    }
  }
  return false;
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
