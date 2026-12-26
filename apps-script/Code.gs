/**
 * CHMSU ROTC Unit - Google Apps Script Web App
 *
 * Used ONLY for "Generate Google Sheet" (one-way grade sheet export).
 * All live data (cadets, attendance, grades, platoons, org charts) is stored in Supabase.
 */

const GRADE_TEMPLATE_ID = '1oDiyQqBheCL5c02TQCZf2mEdhpWYtK4PTa9VlIqeFx4';

function doGet() {
  return json_({
    ok: true,
    service: 'CHMSU ROTC Google Sheet Exporter',
    serverTime: Utilities.formatDate(new Date(), 'Asia/Manila', 'yyyy-MM-dd HH:mm:ss')
  });
}

function doPost(e) {
  try {
    const body = parseBody_(e);
    if (body.action !== 'admin_generate_gsheet') {
      return json_({ success: false, code: 'BAD_ACTION', message: 'Unsupported action: ' + (body.action || 'none') });
    }
    const cfg = supabaseConfig_();
    if (!cfg) {
      return json_({ success: false, code: 'NOT_CONFIGURED', message: 'Supabase is not configured in Script Properties.' });
    }
    const token = String(body.accessToken || '').trim();
    if (!token) {
      return json_({ success: false, code: 'UNAUTHORIZED', message: 'Please sign in with Google.' });
    }
    const auth = verifySupabaseGoogleAdmin_(cfg, token);
    if (!auth.ok) {
      return json_({ success: false, code: 'UNAUTHORIZED', message: auth.message });
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      return json_(adminGenerateGsheet_(body, auth));
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return json_({ success: false, code: 'SERVER_ERROR', message: String(err && err.message || err) });
  }
}

function parseBody_(e) {
  if (e && e.postData && e.postData.contents) {
    try { return JSON.parse(e.postData.contents); } catch (_) {}
  }
  return (e && e.parameter) || {};
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function cleanName_(s) {
  return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().replace(/^[=+\-@]+/, '').trim().slice(0, 80);
}

function supabaseConfig_() {
  const p = PropertiesService.getScriptProperties();
  const url = String(p.getProperty('SUPABASE_URL') || '').trim().replace(/\/+$/, '');
  const key = String(p.getProperty('SUPABASE_SERVICE_ROLE_KEY') || '').trim();
  return (url && key) ? { url: url, key: key } : null;
}

function supabaseRequest_(cfg, method, path, body, extraHeaders) {
  const hdrs = { apikey: cfg.key };
  if (!/^sb_/.test(cfg.key)) hdrs.Authorization = 'Bearer ' + cfg.key;
  if (extraHeaders) {
    Object.keys(extraHeaders).forEach(function (k) { hdrs[k] = extraHeaders[k]; });
  }
  const opts = { method: method, headers: hdrs, muteHttpExceptions: true };
  if (body !== undefined) {
    opts.contentType = 'application/json';
    opts.payload = JSON.stringify(body);
  }
  const res = UrlFetchApp.fetch(cfg.url + path, opts);
  const code = res.getResponseCode();
  const text = res.getContentText() || '';
  if (code >= 300) throw new Error('Supabase error (' + code + '): ' + text);
  if (!text) return null;
  try { return JSON.parse(text); } catch (_) { return text; }
}

function verifySupabaseGoogleAdmin_(cfg, accessToken) {
  const cache = CacheService.getScriptCache();
  const tokHash = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, accessToken)).slice(0, 24);
  const cachedEmail = cache.get('adm_ok_' + tokHash);
  if (cachedEmail) return { ok: true, email: cachedEmail };

  const res = UrlFetchApp.fetch(cfg.url + '/auth/v1/user', {
    method: 'get',
    headers: { apikey: cfg.key, Authorization: 'Bearer ' + accessToken },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    return { ok: false, message: 'Session expired or invalid. Please sign in with Google again.' };
  }
  const user = JSON.parse(res.getContentText() || '{}');
  const email = String(user.email || '').trim().toLowerCase();
  if (!email) return { ok: false, message: 'Invalid Supabase user session.' };

  const allowed = supabaseRequest_(cfg, 'get', '/rest/v1/admin_users?email=eq.' + encodeURIComponent(email) + '&select=email') || [];
  if (!allowed.length) {
    return { ok: false, message: 'Access denied for ' + email + '. Ask the Unit Admin to add your Gmail to Supabase admin_users.' };
  }
  cache.put('adm_ok_' + tokHash, email, 300);
  return { ok: true, email: email };
}

function colLetter_(zeroIdx) {
  let s = '', n = zeroIdx;
  while (n >= 0) {
    s = String.fromCharCode((n % 26) + 65) + s;
    n = Math.floor(n / 26) - 1;
  }
  return s;
}

function adminGenerateGsheet_(body, auth) {
  const list = Array.isArray(body.rows) ? body.rows : [];
  if (!list.length) {
    return { success: false, code: 'EMPTY', message: 'No cadet grade rows to generate.' };
  }
  const sem = body.semester === '2nd' ? '2nd' : '1st';
  const semLabel = sem === '2nd' ? '2ND SEMESTER' : '1ST SEMESTER';
  const semShort = sem === '2nd' ? '2ND_SEM' : '1ST_SEM';
  const msLabel = sem === '2nd' ? 'MS2' : 'MS1';
  const ay = cleanName_(body.ay || '2026-2027').slice(0, 20) || '2026-2027';
  const ayShort = ay.replace(/20(\d{2})/g, '$1');
  const dates = Array.isArray(body.dates) ? body.dates.slice(0, 8).map(function (d) { return String(d || '').trim(); }) : [];
  while (dates.length < 8) dates.push('');
  const sessionTypes = Array.isArray(body.sessionTypes) ? body.sessionTypes.slice(0, 8).map(function (s) { return cleanName_(s || '').slice(0, 60); }) : [];

  const newName = 'CHMSURU_' + msLabel + '-AY' + ayShort + '_ATTENDANCE_DEMERIT_GRADES_' + semShort;
  const tplFile = DriveApp.getFileById(GRADE_TEMPLATE_ID);
  const copyFile = tplFile.makeCopy(newName);
  let ss;
  try {
    ss = SpreadsheetApp.openById(copyFile.getId());
  } catch (err) {
    copyFile.setTrashed(true);
    return {
      success: false,
      code: 'TEMPLATE_NOT_GSHEET',
      message: 'Template file (' + GRADE_TEMPLATE_ID + ') is not a native Google Sheet.'
    };
  }

  const ws1 = ss.getSheetByName('TALISAY (Cadets)') || ss.getSheets()[0];
  const tplLastRow = Math.max(4, ws1.getLastRow());
  const tplCount = tplLastRow - 3;

  ws1.getRange(4, 1, tplCount, 5).clearContent();
  ws1.getRange(4, 6, tplCount, 8).setValue(false);
  ws1.getRange(4, 16, tplCount, 8).clearContent();
  ws1.getRange(4, 27, tplCount, 2).clearContent();

  ws1.getRange('A1').setValue(semLabel + ' AY ' + ay);
  ws1.getRange(3, 6, 1, 8).setValues([dates]);
  ws1.getRange(3, 16, 1, 8).setValues([dates]);

  const N = list.length;
  if (N > tplCount) {
    const extra = N - tplCount;
    ws1.insertRowsAfter(tplLastRow, extra);
    ws1.getRange(4, 1, 1, 30).copyTo(
      ws1.getRange(tplLastRow + 1, 1, extra, 30),
      SpreadsheetApp.CopyPasteType.PASTE_NORMAL,
      false
    );
  } else if (N < tplCount) {
    ws1.deleteRows(4 + N, tplCount - N);
  }

  const aeRows = [], attRows = [], demRows = [], examRows = [];
  for (let i = 0; i < N; i++) {
    const r = list[i] || {};
    const nrRaw = r.nr != null && r.nr !== '' ? String(r.nr).trim() : String(i + 1);
    const nrVal = /^\d+$/.test(nrRaw) ? Number(nrRaw) : nrRaw;
    aeRows.push([
      nrVal,
      cleanName_(r.name || ''),
      cleanName_(r.designation || ''),
      cleanName_(r.gender || ''),
      cleanName_(r.course || '')
    ]);
    const att = [], dem = [];
    for (let k = 0; k < 8; k++) {
      att.push(!!(Array.isArray(r.attendance) && r.attendance[k]));
      const dv = Array.isArray(r.demerit) ? Number(r.demerit[k]) : 0;
      dem.push(isFinite(dv) && dv > 0 ? dv : 1);
    }
    attRows.push(att);
    demRows.push(dem);
    const mid = r.midterm !== '' && r.midterm != null && isFinite(Number(r.midterm)) ? Number(r.midterm) : '';
    const end = r.endterm !== '' && r.endterm != null && isFinite(Number(r.endterm)) ? Number(r.endterm) : '';
    examRows.push([mid, end]);
  }

  ws1.getRange(4, 1, N, 5).setValues(aeRows);
  ws1.getRange(4, 6, N, 8).setValues(attRows);
  ws1.getRange(4, 16, N, 8).setValues(demRows);
  ws1.getRange(4, 27, N, 2).setValues(examRows);

  const ws2 = ss.getSheetByName('Summary & Audit');
  if (ws2) {
    const lastRow = 3 + N;
    const sheet1Name = "'" + ws1.getName().replace(/'/g, "''") + "'";
    const hasDay8 = !!(dates[7] || (sessionTypes[7] && sessionTypes[7].trim()));
    const dayCount = hasDay8 ? 8 : 7;

    ws2.getRange('A1').setValue('CHMSURU ' + msLabel + '-AY' + ayShort + ' MIDTERM ATTENDANCE & DEMERIT SUMMARY (' + semLabel + ')');
    ws2.getRange('A2').setValue('Automated cross-match of ' + N + ' Talisay cadets across ' + dayCount + ' training dates (Scoring: 5 = Perfect, 4 = No Log-out, 3 = Late, 1 = Absent)');

    const ovCheck = String(ws2.getRange('A12').getValue() || '').toUpperCase();
    if (dayCount === 8 && ovCheck.indexOf('OVERALL') !== -1) {
      ws2.insertRowBefore(12);
      ws2.getRange('A11:J11').copyTo(ws2.getRange('A12:J12'), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    } else if (dayCount === 7 && ovCheck.indexOf('OVERALL') === -1 && String(ws2.getRange('A13').getValue() || '').toUpperCase().indexOf('OVERALL') !== -1) {
      ws2.deleteRow(12);
    }

    const sumRows = [];
    for (let i = 0; i < dayCount; i++) {
      const rNum = 5 + i;
      const ac = colLetter_(5 + i);
      const dc = colLetter_(15 + i);
      sumRows.push([
        dates[i] || '',
        sessionTypes[i] || 'Time-in & Time-out',
        '=COUNTA(' + sheet1Name + '!B4:B' + lastRow + ')',
        '=COUNTIF(' + sheet1Name + '!' + ac + '4:' + ac + lastRow + ', TRUE)',
        '=D' + rNum + '/C' + rNum,
        '=COUNTIF(' + sheet1Name + '!' + dc + '4:' + dc + lastRow + ', 5)',
        '=COUNTIF(' + sheet1Name + '!' + dc + '4:' + dc + lastRow + ', 4)',
        '=COUNTIF(' + sheet1Name + '!' + dc + '4:' + dc + lastRow + ', 3)',
        '=COUNTIF(' + sheet1Name + '!' + dc + '4:' + dc + lastRow + ', 1)',
        '=AVERAGE(' + sheet1Name + '!' + dc + '4:' + dc + lastRow + ')'
      ]);
    }
    ws2.getRange(5, 1, dayCount, 10).setValues(sumRows);

    const ovRow = 5 + dayCount;
    const endSumR = 4 + dayCount;
    ws2.getRange(ovRow, 1, 1, 10).setValues([[
      'OVERALL / AVERAGE',
      'All ' + dayCount + ' Training Days',
      '=AVERAGE(C5:C' + endSumR + ')',
      '=AVERAGE(D5:D' + endSumR + ')',
      '=AVERAGE(E5:E' + endSumR + ')',
      '=SUM(F5:F' + endSumR + ')',
      '=SUM(G5:G' + endSumR + ')',
      '=SUM(H5:H' + endSumR + ')',
      '=SUM(I5:I' + endSumR + ')',
      '=AVERAGE(J5:J' + endSumR + ')'
    ]]);
  }

  SpreadsheetApp.flush();
  try {
    if (auth && auth.email) copyFile.addEditor(auth.email);
  } catch (_) {}
  let xlsxBase64 = '';
  try {
    const expRes = UrlFetchApp.fetch(
      'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx',
      {
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
        muteHttpExceptions: true
      }
    );
    if (expRes.getResponseCode() === 200) {
      xlsxBase64 = Utilities.base64Encode(expRes.getBlob().getBytes());
    }
  } catch (_) {}
  return { success: true, code: 'OK', url: ss.getUrl(), id: ss.getId(), name: newName, count: N, xlsxBase64: xlsxBase64 };
}
