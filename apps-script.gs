// Google Apps Script — SAB Mission Audit Backend (Churches + Schools)
// 1. Open your Church Google Sheet -> Extensions -> Apps Script
// 2. Paste this entire file and save
// 3. Change the passwords below for 'keith' and 'charlie'
// 4. Deploy -> New deployment -> Web app -> Execute as: Me -> Who has access: Anyone
// 5. Copy the Web App URL (ends with /exec) into APPS_SCRIPT_URL in index.html

const CHURCH_ID = '1Kw04DaAB0AG1mrv_nqrXuHmbYVdvJ1b8DKZkRYBCIyo';
const SCHOOL_ID = '1JmzWY0wpXu6GXMdtXRRQjO_PpOH0oHiNRjPA5BBlrUU';
const CHURCH_GIDS = { '2023': 0, '2024': 1678278838, '2025': 290369180, '2026': 2070450240 };
const SCHOOL_GIDS = { '2023': 0, '2024': 308447492,  '2025': 816919702, '2026': 1527293539 };
const DIRECTORY_GID = 2032259170;

// Configure allowed users (loginId in lowercase -> { name, password, role })
const USERS = {
  keith:   { name: 'Keith',   password: 'CHANGE_KEITH_PIN',   role: 'auditor' },
  charlie: { name: 'Charlie', password: 'CHANGE_CHARLIE_PIN', role: 'auditor' },
  guest:   { name: 'Guest',   password: '777',                role: 'viewer' },
};

// Simple HMAC-less session secret (change to any random string)
const SESSION_SALT = 'sab-mission-audit-2026';

function getUserPassword(userId) {
  const stored = PropertiesService.getScriptProperties().getProperty('pw_' + userId);
  return stored !== null ? stored : (USERS[userId] ? USERS[userId].password : '');
}

function makeToken(userId) {
  const raw = userId + '|' + getUserPassword(userId) + '|' + SESSION_SALT;
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw);
  return bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

function verifyToken(userId, token) {
  const id = (userId || '').toLowerCase().trim();
  if (!USERS[id] || !token) return null;
  return makeToken(id) === token ? { id, name: USERS[id].name, role: USERS[id].role || 'auditor' } : null;
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheetByGid(ssId, gid) {
  const ss = SpreadsheetApp.openById(ssId);
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getSheetId() === Number(gid)) return sheets[i];
  }
  return null;
}

function findHeaderRow(sheet) {
  const maxR = Math.min(8, sheet.getLastRow());
  const maxC = Math.max(12, sheet.getLastColumn());
  const vals = sheet.getRange(1, 1, maxR, maxC).getValues();
  const KEYWORDS = ['wilayah','daerah','gereja','school','status','bank','fund','balance','type','collection','pic','tithes','offerings','audited by'];
  let bestIdx = 0, bestScore = -1;
  for (let i = 0; i < vals.length; i++) {
    const str = vals[i].map(c => String(c || '').toLowerCase()).join(' ');
    let score = 0;
    KEYWORDS.forEach(kw => { if (str.indexOf(kw) !== -1) score++; });
    if (score > bestScore) { bestScore = score; bestIdx = i; }
  }
  return {
    headerRowNum: bestIdx + 1,
    headers: vals[bestIdx].map(h => String(h || '').toLowerCase().trim())
  };
}

function findColIndex(headers, ...candidates) {
  for (let i = 0; i < candidates.length; i++) {
    const c = candidates[i].toLowerCase();
    const idx = headers.findIndex(h => h.indexOf(c) !== -1);
    if (idx !== -1) return idx;
  }
  return -1;
}

function logEdit(userName, action, type, year, targetName, details) {
  try {
    const ss = SpreadsheetApp.openById(CHURCH_ID);
    let logSheet = ss.getSheetByName('Edit Log');
    if (!logSheet) {
      logSheet = ss.insertSheet('Edit Log');
      logSheet.appendRow(['Timestamp', 'Auditor', 'Action', 'Facility Type', 'Year', 'Name', 'Details']);
    }
    logSheet.appendRow([new Date(), userName, action, type, year, targetName, details]);
  } catch (e) {}
}

function findDirectorySheet(ss) {
  const sheets = ss.getSheets();
  if (typeof DIRECTORY_GID !== 'undefined' && DIRECTORY_GID) {
    for (let i = 0; i < sheets.length; i++) {
      if (sheets[i].getSheetId() === Number(DIRECTORY_GID)) return sheets[i];
    }
  }
  const candidates = ['directoty', 'directory', 'pic directory', 'master directory', 'directory master', 'pic'];
  for (let c = 0; c < candidates.length; c++) {
    for (let i = 0; i < sheets.length; i++) {
      if (sheets[i].getName().toLowerCase().trim() === candidates[c]) return sheets[i];
    }
  }
  return null;
}

function getOrCreateDirectorySheet(ss) {
  let sheet = findDirectorySheet(ss);
  if (!sheet) {
    sheet = ss.insertSheet('Directoty');
    sheet.appendRow(['WILAYAH', 'DAERAH', 'GEREJA', 'PASTOR', 'PASTOR PHONE', 'TREASURER', 'TREASURER PHONE']);
  }
  return sheet;
}

function findDirectoryColumns(sheet) {
  const maxR = Math.min(8, Math.max(1, sheet.getLastRow()));
  const maxC = Math.max(8, sheet.getLastColumn());
  const vals = sheet.getRange(1, 1, maxR, maxC).getValues();
  const KEYWORDS = ['wilayah', 'daerah', 'pastor', 'treasurer', 'bendahari', 'pic', 'church', 'gereja', 'school', 'phone', 'tel', 'hp', 'type'];
  let bestIdx = 0, bestScore = -1;
  for (let i = 0; i < vals.length; i++) {
    const str = vals[i].map(c => String(c || '').toLowerCase()).join(' ');
    let score = 0;
    KEYWORDS.forEach(kw => { if (str.indexOf(kw) !== -1) score++; });
    if (score > bestScore) { bestScore = score; bestIdx = i; }
  }
  const headers = vals[bestIdx].map(h => String(h || '').toLowerCase().trim());
  const isPhone = h => /phone|tel|hp|contact|mobile|\bno\b/.test(h);
  const pastorPhoneIdx = headers.findIndex(h => h.indexOf('pastor') !== -1 && isPhone(h));
  const pastorIdx = headers.findIndex((h, idx) => idx !== pastorPhoneIdx && h.indexOf('pastor') !== -1);
  const picIdx = headers.findIndex(h => (h.indexOf('treasurer') !== -1 || h.indexOf('bendahari') !== -1 || h.indexOf('pic') !== -1) && !isPhone(h));
  const phoneIdx = headers.findIndex((h, idx) => idx !== pastorPhoneIdx && isPhone(h));
  const wilIdx = headers.findIndex(h => h.indexOf('wilayah') !== -1);
  const daerIdx = headers.findIndex(h => h.indexOf('daerah') !== -1);
  const typeIdx = headers.findIndex(h => h.indexOf('type') !== -1 || h.indexOf('category') !== -1);
  let nameIdx = headers.findIndex(h => h.indexOf('church / school') !== -1 || h.indexOf('gereja') !== -1 || h.indexOf('church') !== -1 || h.indexOf('school') !== -1 || h.indexOf('facility') !== -1);
  if (nameIdx === -1) nameIdx = headers.findIndex((h, idx) => idx !== pastorIdx && idx !== picIdx && h.indexOf('name') !== -1);
  return {
    headerRowNum: bestIdx + 1,
    headers,
    cols: { wilIdx, daerIdx, pastorIdx, pastorPhoneIdx, typeIdx, nameIdx, picIdx, phoneIdx }
  };
}

function getOrCreateChecklistSheet(ss) {
  let sheet = ss.getSheetByName('Audit Checklist');
  if (!sheet) {
    sheet = ss.insertSheet('Audit Checklist');
    sheet.appendRow([
      'Timestamp', 'Year', 'Wilayah', 'Daerah', 'Gereja', 'Tarikh', 'Auditor',
      'Bendahari Nama', 'Bendahari Tel', 'Ya', 'Tidak', 'NA', 'Catatan',
      'Checklist JSON', 'Sig Bendahari', 'Sig Auditor'
    ]);
  }
  return sheet;
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const action = body.action;

    if (action === 'login') {
      const id = (body.userId || '').toLowerCase().trim();
      const pw = (body.password || '').trim();
      if (!USERS[id] || getUserPassword(id) !== pw) {
        return jsonOut({ ok: false, error: 'Invalid Login ID or password.' });
      }
      return jsonOut({ ok: true, userId: id, name: USERS[id].name, role: USERS[id].role || 'auditor', token: makeToken(id) });
    }

    const user = verifyToken(body.userId, body.token);
    if (!user) {
      return jsonOut({ ok: false, error: 'Session expired. Please log in again.' });
    }
    if (user.role === 'viewer') {
      return jsonOut({ ok: false, error: 'Guest account is view-only.' });
    }

    if (action === 'getChecklists') {
      const ss = SpreadsheetApp.openById(CHURCH_ID);
      const sheet = ss.getSheetByName('Audit Checklist');
      if (!sheet || sheet.getLastRow() <= 1) {
        return jsonOut({ ok: true, checklists: [] });
      }
      const lastRow = sheet.getLastRow();
      const vals = sheet.getRange(2, 1, lastRow - 1, 16).getValues();
      const checklists = vals.map(r => {
        let parsed = {};
        try { parsed = JSON.parse(String(r[13] || '{}')); } catch (e) {}
        return {
          timestamp: r[0] instanceof Date ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : String(r[0] || ''),
          year: String(r[1] || ''),
          wilayah: String(r[2] || ''),
          daerah: String(r[3] || ''),
          gereja: String(r[4] || ''),
          tarikh: r[5] instanceof Date ? Utilities.formatDate(r[5], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[5] || ''),
          auditor: String(r[6] || ''),
          bendahariNama: String(r[7] || ''),
          bendahariTel: String(r[8] || ''),
          ya: Number(r[9] || 0),
          tidak: Number(r[10] || 0),
          na: Number(r[11] || 0),
          catatan: String(r[12] || ''),
          items: parsed.items || {},
          remarks: parsed.remarks || {},
          sigBendahari: String(r[14] || ''),
          sigAuditor: String(r[15] || '')
        };
      }).reverse();
      return jsonOut({ ok: true, checklists });
    }

    if (action === 'saveChecklist') {
      const ss = SpreadsheetApp.openById(CHURCH_ID);
      const sheet = getOrCreateChecklistSheet(ss);
      const d = body.data || {};
      const year = String(d.year || '').trim();
      const wilayah = String(d.wilayah || '').trim();
      const daerah = String(d.daerah || '').trim();
      const gereja = String(d.gereja || '').trim();
      if (!year || !gereja) return jsonOut({ ok: false, error: 'Year and Church (Gereja) are required.' });

      const items = d.items || {};
      const remarks = d.remarks || {};
      let ya = 0, tidak = 0, na = 0;
      Object.keys(items).forEach(k => {
        if (items[k] === 'Ya') ya++;
        else if (items[k] === 'Tidak') tidak++;
        else if (items[k] === 'NA') na++;
      });

      const sigB = String(d.sigBendahari || '').slice(0, 48000);
      const sigA = String(d.sigAuditor || '').slice(0, 48000);
      const rowArr = [
        new Date(),
        year,
        wilayah,
        daerah,
        gereja,
        String(d.tarikh || ''),
        String(d.auditor || user.name),
        String(d.bendahariNama || ''),
        String(d.bendahariTel || ''),
        ya,
        tidak,
        na,
        String(d.catatan || ''),
        JSON.stringify({ items, remarks }),
        sigB,
        sigA
      ];

      const lastRow = sheet.getLastRow();
      let existingRow = -1;
      if (lastRow >= 2) {
        const keys = sheet.getRange(2, 2, lastRow - 1, 4).getDisplayValues();
        for (let i = 0; i < keys.length; i++) {
          if (
            String(keys[i][0]).trim() === year &&
            String(keys[i][3]).toLowerCase().trim() === gereja.toLowerCase() &&
            (!wilayah || String(keys[i][1]).toLowerCase().trim() === wilayah.toLowerCase())
          ) {
            existingRow = i + 2;
            break;
          }
        }
      }

      if (existingRow !== -1) {
        sheet.getRange(existingRow, 1, 1, 16).setValues([rowArr]);
        logEdit(user.name, 'UPDATE', 'checklist', year, gereja, 'Ya: ' + ya + ', Tidak: ' + tidak + ', N/A: ' + na);
      } else {
        sheet.appendRow(rowArr);
        logEdit(user.name, 'ADD', 'checklist', year, gereja, 'Ya: ' + ya + ', Tidak: ' + tidak + ', N/A: ' + na);
      }
      return jsonOut({ ok: true, message: 'Checklist saved to Google Sheet' });
    }

    if (action === 'deleteChecklist') {
      const pw = String(body.password || '').trim();
      if (!pw || getUserPassword(user.id) !== pw) {
        return jsonOut({ ok: false, error: 'Incorrect password for ' + user.name + '.' });
      }
      const ss = SpreadsheetApp.openById(CHURCH_ID);
      const sheet = ss.getSheetByName('Audit Checklist');
      if (!sheet || sheet.getLastRow() <= 1) return jsonOut({ ok: false, error: 'Audit Checklist tab is empty.' });
      const year = String(body.year || '').trim();
      const wilayah = String(body.wilayah || '').toLowerCase().trim();
      const gereja = String(body.gereja || '').toLowerCase().trim();
      if (!gereja) return jsonOut({ ok: false, error: 'Church name is required.' });
      const lastRow = sheet.getLastRow();
      const keys = sheet.getRange(2, 2, lastRow - 1, 4).getDisplayValues();
      let targetRow = -1;
      for (let i = 0; i < keys.length; i++) {
        if (
          String(keys[i][0]).trim() === year &&
          String(keys[i][3]).toLowerCase().trim() === gereja &&
          (!wilayah || String(keys[i][1]).toLowerCase().trim() === wilayah)
        ) {
          targetRow = i + 2;
          break;
        }
      }
      if (targetRow === -1) return jsonOut({ ok: false, error: 'Checklist not found in sheet.' });
      sheet.deleteRow(targetRow);
      logEdit(user.name, 'DELETE', 'checklist', year, body.gereja || gereja, 'Deleted saved checklist');
      return jsonOut({ ok: true, message: 'Checklist deleted' });
    }

    if (action === 'getDirectory') {
      const ss = SpreadsheetApp.openById(CHURCH_ID);
      const sheet = findDirectorySheet(ss);
      if (!sheet) {
        return jsonOut({ ok: true, sheetExists: false, rows: [] });
      }
      const lastRow = sheet.getLastRow();
      const { headerRowNum, cols } = findDirectoryColumns(sheet);
      if (lastRow <= headerRowNum) {
        return jsonOut({ ok: true, sheetExists: true, rows: [] });
      }
      const numCols = Math.max(8, sheet.getLastColumn());
      const vals = sheet.getRange(headerRowNum + 1, 1, lastRow - headerRowNum, numCols).getDisplayValues();
      const rows = [];
      let lastWil = '', lastDaer = '', lastPastor = '', lastPastorPhone = '';
      for (let i = 0; i < vals.length; i++) {
        const r = vals[i];
        if (!r.some(v => String(v || '').trim() !== '')) continue;
        const get = idx => (idx >= 0 && idx < r.length) ? String(r[idx] || '').trim() : '';
        let wil = get(cols.wilIdx);
        let daer = get(cols.daerIdx);
        let pastor = get(cols.pastorIdx);
        let pastorPhone = get(cols.pastorPhoneIdx);
        const rawType = get(cols.typeIdx);
        const name = get(cols.nameIdx);
        const pic = get(cols.picIdx);
        const phone = get(cols.phoneIdx);

        if (wil) lastWil = /^\d+$/.test(wil) ? 'Wilayah ' + wil : wil;
        else wil = lastWil;

        if (daer) {
          if (daer.toLowerCase() !== lastDaer.toLowerCase()) {
            lastPastor = '';
            lastPastorPhone = '';
          }
          lastDaer = daer;
        } else {
          daer = lastDaer;
          if (!pastor) pastor = lastPastor;
          if (!pastorPhone) pastorPhone = lastPastorPhone;
        }
        if (pastor) lastPastor = pastor;
        if (pastorPhone) lastPastorPhone = pastorPhone;

        if (!name && !pic && !pastor) continue;
        rows.push({
          _rowNum: headerRowNum + 1 + i,
          wilayah: wil,
          daerah: daer,
          pastor,
          pastorPhone,
          type: rawType || (/school|sekolah|adventist school|sma|smk|srk|sk /i.test(name) ? 'School' : 'Church'),
          name,
          pic,
          phone
        });
      }
      return jsonOut({ ok: true, sheetExists: true, sheetName: sheet.getName(), rows });
    }

    if (action === 'addDirectory') {
      const ss = SpreadsheetApp.openById(CHURCH_ID);
      const sheet = getOrCreateDirectorySheet(ss);
      const { headers, cols } = findDirectoryColumns(sheet);
      const f = body.fields || {};
      const newRow = new Array(Math.max(headers.length, 8)).fill('');
      const setAt = (idx, val) => { if (idx !== -1 && val !== undefined) newRow[idx] = val; };
      setAt(cols.wilIdx, f.wilayah || '');
      setAt(cols.daerIdx, f.daerah || '');
      setAt(cols.pastorIdx, f.pastor || '');
      setAt(cols.pastorPhoneIdx, f.pastorPhone || '');
      setAt(cols.typeIdx, f.type || 'Church');
      setAt(cols.nameIdx, f.name || '');
      setAt(cols.picIdx, f.pic || '');
      setAt(cols.phoneIdx, f.phone || '');
      sheet.appendRow(newRow);
      const summary = [
        f.daerah ? 'Daerah: ' + f.daerah : '',
        f.pastor ? 'Pastor: ' + f.pastor : '',
        f.pic ? 'PIC: ' + f.pic : '',
        f.phone ? 'Phone: ' + f.phone : ''
      ].filter(Boolean).join(' | ');
      logEdit(user.name, 'ADD', 'directory', '-', f.name || f.daerah || 'Directory Entry', summary || 'New directory entry');
      return jsonOut({ ok: true, message: 'Directory entry added' });
    }

    if (action === 'updateDirectory') {
      const ss = SpreadsheetApp.openById(CHURCH_ID);
      const sheet = findDirectorySheet(ss);
      if (!sheet) return jsonOut({ ok: false, error: 'Directory tab not found.' });
      const { headerRowNum, cols } = findDirectoryColumns(sheet);
      const lastRow = sheet.getLastRow();
      if (lastRow <= headerRowNum) return jsonOut({ ok: false, error: 'No rows in Directory sheet.' });
      const numCols = Math.max(7, sheet.getLastColumn());
      let rowNum = Number(body.rowNum);
      const matchName = String(body.matchName || '').toLowerCase().trim();
      const matchDaerah = String(body.matchDaerah || '').toLowerCase().trim();

      const allVals = sheet.getRange(headerRowNum + 1, 1, lastRow - headerRowNum, numCols).getValues();
      const rowMatches = idx => {
        const r = allVals[idx];
        if (!r) return false;
        if (matchName && cols.nameIdx !== -1 && String(r[cols.nameIdx] || '').toLowerCase().trim() !== matchName) return false;
        return true;
      };
      if (!rowNum || rowNum <= headerRowNum || rowNum > lastRow || (matchName && !rowMatches(rowNum - headerRowNum - 1))) {
        rowNum = -1;
        let lastDaer = '';
        for (let i = 0; i < allVals.length; i++) {
          if (cols.daerIdx !== -1) {
            const dRaw = String(allVals[i][cols.daerIdx] || '').trim();
            if (dRaw) lastDaer = dRaw.toLowerCase();
          }
          const nVal = cols.nameIdx !== -1 ? String(allVals[i][cols.nameIdx] || '').toLowerCase().trim() : '';
          if (nVal === matchName && (!matchDaerah || lastDaer === matchDaerah)) {
            rowNum = headerRowNum + 1 + i;
            break;
          }
        }
      }
      if (rowNum === -1) return jsonOut({ ok: false, error: 'Directory record not found: ' + (body.matchName || '') });

      const f = body.fields || {};
      const oldDisplay = sheet.getRange(rowNum, 1, 1, numCols).getDisplayValues()[0];
      const newVals = allVals[rowNum - headerRowNum - 1].slice();
      const changes = [];
      const setCell = (label, idx, val) => {
        if (idx === -1 || val === undefined) return;
        const prev = String(oldDisplay[idx] || '').trim();
        const next = String(val || '').trim();
        if (prev !== next) changes.push(label + ': "' + prev + '" -> "' + next + '"');
        newVals[idx] = val;
      };
      setCell('Wilayah', cols.wilIdx, f.wilayah);
      setCell('Daerah', cols.daerIdx, f.daerah);
      setCell('Pastor', cols.pastorIdx, f.pastor);
      setCell('Pastor Phone', cols.pastorPhoneIdx, f.pastorPhone);
      setCell('Type', cols.typeIdx, f.type);
      setCell('Church / School', cols.nameIdx, f.name);
      setCell('Treasurer (PIC)', cols.picIdx, f.pic);
      setCell('Phone Number', cols.phoneIdx, f.phone);
      sheet.getRange(rowNum, 1, 1, numCols).setValues([newVals]);
      logEdit(user.name, 'UPDATE', 'directory', '-', f.name || body.matchName || ('Row ' + rowNum), changes.length ? changes.join(' | ') : 'Saved (no field changes)');
      return jsonOut({ ok: true, message: 'Directory entry updated' });
    }

    if (action === 'updateDaerahPastor') {
      const ss = SpreadsheetApp.openById(CHURCH_ID);
      const sheet = findDirectorySheet(ss);
      if (!sheet) return jsonOut({ ok: false, error: 'Directory tab not found.' });
      const { headerRowNum, cols } = findDirectoryColumns(sheet);
      if (cols.daerIdx === -1 || cols.pastorIdx === -1) {
        return jsonOut({ ok: false, error: 'Daerah or Pastor column not found in Directory sheet.' });
      }
      const targetDaerah = String(body.daerah || '').toLowerCase().trim();
      if (!targetDaerah) return jsonOut({ ok: false, error: 'Daerah is required.' });
      const lastRow = sheet.getLastRow();
      if (lastRow <= headerRowNum) return jsonOut({ ok: false, error: 'No rows in Directory sheet.' });
      const vals = sheet.getRange(headerRowNum + 1, 1, lastRow - headerRowNum, Math.max(8, sheet.getLastColumn())).getDisplayValues();
      let lastDaer = '';
      let updated = 0;
      const newPastor = String(body.pastor || '').trim();
      const newPastorPhone = String(body.pastorPhone || '').trim();
      for (let i = 0; i < vals.length; i++) {
        const dRaw = String(vals[i][cols.daerIdx] || '').trim();
        if (dRaw) lastDaer = dRaw;
        const effectiveDaer = (dRaw || lastDaer).toLowerCase();
        if (effectiveDaer === targetDaerah) {
          const rNum = headerRowNum + 1 + i;
          // Update if the cell matches explicitly OR is the first row of the block / already holds a value
          if (dRaw || String(vals[i][cols.pastorIdx] || '').trim() !== '') {
            sheet.getRange(rNum, cols.pastorIdx + 1).setValue(newPastor);
            if (cols.pastorPhoneIdx !== -1) sheet.getRange(rNum, cols.pastorPhoneIdx + 1).setValue(newPastorPhone);
            updated++;
          }
        }
      }
      logEdit(user.name, 'UPDATE', 'directory-pastor', '-', body.daerah, 'Pastor: "' + newPastor + '"' + (newPastorPhone ? ' | Phone: "' + newPastorPhone + '"' : '') + ' (' + updated + ' row(s))');
      return jsonOut({ ok: true, updated, message: 'Daerah Pastor updated' });
    }

    if (action === 'getAuditLog') {
      const ss = SpreadsheetApp.openById(CHURCH_ID);
      const logSheet = ss.getSheetByName('Edit Log');
      if (!logSheet || logSheet.getLastRow() <= 1) {
        return jsonOut({ ok: true, logs: [] });
      }
      const lastRow = logSheet.getLastRow();
      const startRow = Math.max(2, lastRow - 199);
      const vals = logSheet.getRange(startRow, 1, lastRow - startRow + 1, 7).getValues();
      const logs = vals.reverse().map(r => ({
        timestamp: r[0] instanceof Date ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss') : String(r[0] || ''),
        auditor: String(r[1] || ''),
        action: String(r[2] || ''),
        type: String(r[3] || ''),
        year: String(r[4] || ''),
        name: String(r[5] || ''),
        details: String(r[6] || '')
      }));
      return jsonOut({ ok: true, logs });
    }

    if (action === 'changePassword') {
      const curPw = (body.currentPassword || '').trim();
      const newPw = (body.newPassword || '').trim();
      if (!curPw || !newPw) return jsonOut({ ok: false, error: 'Current and new password are required.' });
      if (newPw.length < 3) return jsonOut({ ok: false, error: 'New password must be at least 3 characters.' });
      if (getUserPassword(user.id) !== curPw) return jsonOut({ ok: false, error: 'Current password is incorrect.' });
      PropertiesService.getScriptProperties().setProperty('pw_' + user.id, newPw);
      logEdit(user.name, 'CHANGE_PW', 'account', '-', user.name, 'Password updated');
      return jsonOut({ ok: true, token: makeToken(user.id), message: 'Password updated successfully.' });
    }

    const type = body.type === 'school' ? 'school' : 'church';
    const year = String(body.year || '2025');
    const ssId = type === 'school' ? SCHOOL_ID : CHURCH_ID;
    const gid = type === 'school' ? SCHOOL_GIDS[year] : CHURCH_GIDS[year];
    if (gid === undefined) return jsonOut({ ok: false, error: 'Invalid year: ' + year });

    const sheet = getSheetByGid(ssId, gid);
    if (!sheet) return jsonOut({ ok: false, error: 'Sheet tab not found for ' + type + ' ' + year });

    const { headerRowNum, headers } = findHeaderRow(sheet);
    const fields = body.fields || {};

    if (action === 'add') {
      const newRow = new Array(Math.max(headers.length, 11)).fill('');
      const setField = (val, ...keys) => {
        if (val === undefined || val === null) return;
        const idx = findColIndex(headers, ...keys);
        if (idx !== -1) newRow[idx] = val;
      };
      if (type === 'church') {
        setField(fields.wilayah, 'wilayah');
        setField(fields.daerah, 'daerah');
        setField(fields.gereja, 'gereja');
        setField(fields.type, 'type');
        setField(fields.bank, 'bank record', 'bank');
        setField(fields.fund, 'closing fund bal', 'fund', 'balance');
        setField(fields.tithes, 'tithes', 'tithe');
        setField(fields.offerings, 'offerings', 'offering');
        setField(fields.status, 'status');
        setField(fields.collection, 'report collection', 'collection');
        setField(fields.auditor, 'audited by', 'auditor');
      } else {
        setField(fields.school, 'school');
        setField(fields.bank, 'bank record', 'bank');
        setField(fields.fund, 'closing fund bal', 'fund', 'balance');
        setField(fields.status, 'status');
        setField(fields.pic, 'school pic', 'pic', 'headmaster');
        setField(fields.collection, 'report collection', 'collection');
        setField(fields.auditor, 'audited by', 'auditor');
      }
      sheet.appendRow(newRow);
      const itemName = type === 'church' ? (fields.gereja || '') : (fields.school || '');
      const summary = Object.keys(fields)
        .filter(k => fields[k] !== undefined && String(fields[k]).trim() !== '')
        .map(k => k + ': ' + fields[k])
        .join(' | ');
      logEdit(user.name, 'ADD', type, year, itemName, summary || 'New record');
      return jsonOut({ ok: true, message: 'Added successfully' });
    }

    if (action === 'update') {
      const matchName = (body.matchName || '').toLowerCase().trim();
      const matchWil = (body.matchWil || '').toLowerCase().trim();
      const lastRow = sheet.getLastRow();
      if (lastRow <= headerRowNum) return jsonOut({ ok: false, error: 'No data rows found' });

      const nameCol = findColIndex(headers, type === 'church' ? 'gereja' : 'school');
      const wilCol = type === 'church' ? findColIndex(headers, 'wilayah') : -1;
      if (nameCol === -1) return jsonOut({ ok: false, error: 'Name column not found' });

      const allVals = sheet.getRange(headerRowNum + 1, 1, lastRow - headerRowNum, Math.max(headers.length, 11)).getValues();
      let targetRowIdx = -1;
      let lastSeenWil = '';
      for (let i = 0; i < allVals.length; i++) {
        if (wilCol !== -1) {
          const wRaw = String(allVals[i][wilCol] || '').trim();
          if (wRaw) lastSeenWil = /^\d+$/.test(wRaw) ? 'wilayah ' + wRaw : wRaw.toLowerCase();
        }
        const nVal = String(allVals[i][nameCol] || '').toLowerCase().trim();
        if (nVal === matchName) {
          if (!matchWil || wilCol === -1 || lastSeenWil === matchWil.toLowerCase() || lastSeenWil.replace(/^wilayah\s*/i, '') === matchWil.replace(/^wilayah\s*/i, '')) {
            targetRowIdx = headerRowNum + 1 + i;
            break;
          }
        }
      }
      if (targetRowIdx === -1) return jsonOut({ ok: false, error: 'Record not found in sheet: ' + body.matchName });

      const oldRow = allVals[targetRowIdx - headerRowNum - 1] || [];
      const changes = [];
      const setCell = (label, val, ...keys) => {
        if (val === undefined) return;
        const idx = findColIndex(headers, ...keys);
        if (idx !== -1) {
          const prev = String(oldRow[idx] === undefined || oldRow[idx] === null ? '' : oldRow[idx]).trim();
          const next = String(val === undefined || val === null ? '' : val).trim();
          if (prev !== next) {
            changes.push(label + ': "' + prev + '" -> "' + next + '"');
          }
          sheet.getRange(targetRowIdx, idx + 1).setValue(val);
        }
      };
      if (type === 'church') {
        setCell('Wilayah', fields.wilayah, 'wilayah');
        setCell('Daerah', fields.daerah, 'daerah');
        setCell('Gereja', fields.gereja, 'gereja');
        setCell('Type', fields.type, 'type');
        setCell('Bank Record', fields.bank, 'bank record', 'bank');
        setCell('Closing Fund Bal', fields.fund, 'closing fund bal', 'fund', 'balance');
        setCell('Tithes', fields.tithes, 'tithes', 'tithe');
        setCell('Offerings', fields.offerings, 'offerings', 'offering');
        setCell('Status', fields.status, 'status');
        setCell('Report Collection', fields.collection, 'report collection', 'collection');
        setCell('Audited By', fields.auditor, 'audited by', 'auditor');
      } else {
        setCell('School', fields.school, 'school');
        setCell('Bank Record', fields.bank, 'bank record', 'bank');
        setCell('Closing Fund Bal', fields.fund, 'closing fund bal', 'fund', 'balance');
        setCell('Status', fields.status, 'status');
        setCell('School PIC', fields.pic, 'school pic', 'pic', 'headmaster');
        setCell('Report Collection', fields.collection, 'report collection', 'collection');
        setCell('Audited By', fields.auditor, 'audited by', 'auditor');
      }
      logEdit(user.name, 'UPDATE', type, year, body.matchName, changes.length ? changes.join(' | ') : 'Saved (no field changes)');
      return jsonOut({ ok: true, message: 'Updated successfully' });
    }

    return jsonOut({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message || 'Server error' });
  }
}
