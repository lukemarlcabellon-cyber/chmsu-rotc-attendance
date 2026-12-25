/**
 * QR Code Attendance System - Google Apps Script backend (Web App API)
 *
 * Sheets used (created by running setup() once):
 *   Roster     : ID Number | Full Name | QR Preview (optional formula)
 *   Attendance : ID Number | Full Name | Date | Time In | Status | Time Out | Score
 *
 * Endpoints:
 *   GET  <web-app-url>   -> health check (JSON)
 *   POST <web-app-url>   -> body: {"id":"2024-0001","key":"<optional scanner key>"}
 *   POST <web-app-url>   -> body: {"id":"2024-0001","mode":"IN"|"OUT","key":"<session token>"}   (scanner; OUT only from TIMEOUT_FROM)
 *   POST <web-app-url>   -> body: {"action":"public_search","q":"juan"}   (cadet QR page)
 */

// ===================== CONFIGURATION =====================
const CONFIG = {
  ATTENDANCE_SHEET: 'Attendance',
  ROSTER_SHEET: 'Roster',
  TIMEZONE: 'Asia/Manila',          // Use your local IANA time zone
  LATE_AFTER: '08:00',              // HH:mm (24h). Time-In after this = "Late" (08:00 itself is still on time)
  TIMEOUT_FROM: '11:00',            // HH:mm (24h). Time-Out is only accepted from this time onwards
  TIMEOUT_LABEL: '11:00 AM',        // Same time, as shown in messages
  SCORE_PERFECT: 5,                 // On time + good bearing (default when the cadet scans in)
  SCORE_VIOLATION: 4,               // On time + bearing violation (chosen on the scanner AFTER the scan)
  SCORE_LATE: 3,                    // Late: applied automatically, overrides bearing
  REQUIRE_PASSWORD: true,           // true = scanner stays locked until SCAN_PASSWORD is set and typed on the scanner
  PIN_MAX_FAILS: 10,                // Wrong password tries allowed per 15 minutes before the unlock screen is blocked
  PIN_SESSION_SECONDS: 21600,       // How long a scanner stays unlocked (6 hours is the maximum Apps Script allows)
  COOLDOWN_SECONDS: 60,             // Ignore re-scans of same ID within this window
  REQUIRE_ROSTER: true,             // true = only IDs listed in Roster are accepted
  MAX_SCAN_ROWS: 3000               // How many recent rows to search for today's entry
};

const HEADERS = ['ID Number', 'Full Name', 'Date', 'Time In', 'Status', 'Time Out', 'Score'];

// ===================== ONE-TIME SETUP =====================
/** Run this ONCE from the Apps Script editor (Run > setup). */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // --- Attendance sheet ---
  let att = ss.getSheetByName(CONFIG.ATTENDANCE_SHEET) || ss.insertSheet(CONFIG.ATTENDANCE_SHEET);
  att.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
     .setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
  att.setFrozenRows(1);
  // Plain-text columns keep leading zeros in IDs and prevent Sheets from auto-converting dates/times
  att.getRange('A:F').setNumberFormat('@');
  att.setColumnWidths(1, 7, 130);
  att.setColumnWidth(2, 220);

  // --- Roster sheet ---
  let ros = ss.getSheetByName(CONFIG.ROSTER_SHEET) || ss.insertSheet(CONFIG.ROSTER_SHEET);
  if (ros.getLastRow() === 0) {
    ros.getRange(1, 1, 1, 4).setValues([['ID Number', 'Full Name', 'QR Preview (optional)', 'Platoon']])
       .setFontWeight('bold').setBackground('#188038').setFontColor('#ffffff');
    ros.getRange('A:B').setNumberFormat('@');
    ros.getRange('D:D').setNumberFormat('@');
    ros.getRange(2, 1, 2, 4).setValues([['2024-0001', 'Juan Dela Cruz', '', 'Alpha'], ['2024-0002', 'Maria Santos', '', 'Bravo']]);
    ros.setFrozenRows(1);
    ros.setColumnWidths(1, 2, 180);
  } else if (!String(ros.getRange(1, 4).getDisplayValue()).trim()) {
    ros.getRange(1, 4).setValue('Platoon').setFontWeight('bold').setBackground('#188038').setFontColor('#ffffff');
    ros.getRange('D:D').setNumberFormat('@');
  }
  SpreadsheetApp.getUi && SpreadsheetApp.getActive().toast('Setup complete. Now deploy as a Web App.');
}

// ===================== WEB APP ENDPOINTS =====================
function doGet(e) {
  return json_({
    ok: true,
    service: 'QR Attendance API',
    serverTime: Utilities.formatDate(new Date(), CONFIG.TIMEZONE, "yyyy-MM-dd HH:mm:ss")
  });
}

function doPost(e) {
  try {
    const body = parseBody_(e);

    // Public cadet search (no admin key needed; returns only matching names and IDs).
    if (body.action === 'public_search') return json_(publicSearch_(body.q));

    // Score set from the scanner AFTER a cadet has scanned in (needs the scanner key if one is set).
    if (body.action === 'set_score') return json_(setScore_(body));

    // Scanner unlock: {action:'scanner_login', pin:'123456'} -> {token}. Scans and scores then send that token as "key".
    if (body.action === 'scanner_login') return json_(scannerLogin_(body.pin));

    // Admin actions (add/delete people, sync) are handled separately and protected by ADMIN_KEY.
    if (body.action && body.action !== 'scan') return json_(handleAdmin_(body));

    if (!isAuthorized_(body.key)) {
      return json_({ success: false, code: 'UNAUTHORIZED', message: 'Scanner locked. Enter the password again.' });
    }

    // The scanned text is a cadet NAME (new cards) or a roster ID (older cards).
    const who = resolveScan_(body.id);
    if (!who.id) return json_({ success: false, code: who.code, message: who.message });

    return json_(recordScan_(who.id, body.mode));
  } catch (err) {
    return json_({ success: false, code: 'SERVER_ERROR', message: String(err && err.message || err) });
  }
}

// ===================== CORE LOGIC =====================
function recordScan_(id, mode) {
  mode = String(mode || 'IN').toUpperCase() === 'OUT' ? 'OUT' : 'IN';
  const lock = LockService.getScriptLock();   // Prevents two simultaneous scans from clobbering each other
  lock.waitLock(10000);
  try {
    const cfg = supabaseConfig_();
    if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Database is not configured in Script Properties.' };

    // 1) Look up the person in Supabase cadets
    const cadet = lookupCadet_(cfg, id);
    if (!cadet && CONFIG.REQUIRE_ROSTER) {
      return { success: false, code: 'NOT_REGISTERED', id: id, message: 'ID ' + id + ' is not registered.' };
    }
    const fullName = (cadet && cadet.name) || id;
    const platoon = (cadet && cadet.platoon) || '';

    // 2) Cooldown (stops an accidental double-scan from instantly timing the person out)
    const cache = CacheService.getScriptCache();
    const cacheKey = 'last_' + mode + '_' + id;
    if (cache.get(cacheKey)) {
      return { success: false, code: 'DUPLICATE', id: id, name: fullName,
               message: 'Already scanned a moment ago, ' + fullName + '.' };
    }

    const now = new Date();
    const today = Utilities.formatDate(now, CONFIG.TIMEZONE, 'yyyy-MM-dd');
    const timeSheet = Utilities.formatDate(now, CONFIG.TIMEZONE, 'hh:mm:ss a');
    const timeShort = Utilities.formatDate(now, CONFIG.TIMEZONE, 'hh:mm a');
    const hhmm = Utilities.formatDate(now, CONFIG.TIMEZONE, 'HH:mm');

    // 3) Find today's row for this ID in Supabase attendance
    const found = findTodayAttendance_(cfg, id, today);

    // 3b) TIME OUT mode: only from CONFIG.TIMEOUT_FROM onwards, and only after a Time-In
    if (mode === 'OUT') {
      if (hhmm < CONFIG.TIMEOUT_FROM) {
        return { success: false, code: 'TOO_EARLY', id: id, name: fullName,
                 message: 'Time-Out starts at ' + CONFIG.TIMEOUT_LABEL + ', ' + fullName + '.' };
      }
      if (!found) {
        return { success: false, code: 'NO_TIME_IN', id: id, name: fullName,
                 message: fullName + ', you have no Time-In today.' };
      }
      if (found.timeOut) {
        return { success: false, code: 'ALREADY_TIMED_OUT', id: id, name: fullName, date: today,
                 timeIn: found.timeIn, timeOut: found.timeOut,
                 message: fullName + ', your Time-Out is already recorded.' };
      }
      supabaseRequest_(cfg, 'patch', '/rest/v1/attendance?cadet_id=eq.' + encodeURIComponent(id) + '&att_date=eq.' + encodeURIComponent(today), {
        time_out: timeSheet
      }, { Prefer: 'return=minimal' });
      cache.put(cacheKey, '1', CONFIG.COOLDOWN_SECONDS);
      return {
        success: true, code: 'OK', action: 'TIME_OUT',
        id: id, name: fullName, date: today, time: timeShort, status: found.status, timeIn: found.timeIn,
        message: 'Goodbye ' + fullName + '! Time-Out recorded at ' + timeShort
      };
    }

    // 4a) No entry today -> TIME IN
    if (!found) {
      const status = hhmm > CONFIG.LATE_AFTER ? 'Late' : 'Present';
      const score = status === 'Late' ? CONFIG.SCORE_LATE : CONFIG.SCORE_PERFECT;
      supabaseUpsert_(cfg, 'attendance', 'cadet_id,att_date', [{
        cadet_id: id,
        cadet_name: fullName,
        platoon: platoon,
        att_date: today,
        time_in: timeSheet,
        status: status,
        time_out: '',
        score: String(score)
      }]);
      cache.put(cacheKey, '1', CONFIG.COOLDOWN_SECONDS);
      return {
        success: true, code: 'OK', action: 'TIME_IN',
        id: id, name: fullName, date: today, time: timeShort, status: status, score: score,
        message: 'Welcome ' + fullName + '! Time-In recorded at ' + timeShort
      };
    }

    // 4b) Already recorded today. The scanner can still change the score afterwards (see setScore_).
    return {
      success: false, code: 'ALREADY_COMPLETE', action: 'NONE',
      id: id, name: fullName, date: today, timeIn: found.timeIn, status: found.status, score: found.score,
      message: fullName + ', your attendance is already recorded today.'
    };
  } finally {
    lock.releaseLock();
  }
}

function findTodayAttendance_(cfg, id, today) {
  const rows = supabaseRequest_(cfg, 'get', '/rest/v1/attendance?cadet_id=eq.' + encodeURIComponent(id) + '&att_date=eq.' + encodeURIComponent(today) + '&select=*&limit=1') || [];
  if (!rows.length) return null;
  const r = rows[0];
  return { id: r.id, timeIn: r.time_in || '', status: r.status || '', timeOut: String(r.time_out || '').trim(), score: String(r.score || '').trim() };
}

function lookupCadet_(cfg, id) {
  const rows = supabaseRequest_(cfg, 'get', '/rest/v1/cadets?id=eq.' + encodeURIComponent(id) + '&select=id,name,platoon&limit=1') || [];
  if (rows.length) return rows[0];
  const all = supabaseRequest_(cfg, 'get', '/rest/v1/cadets?select=id,name,platoon') || [];
  const t = String(id || '').trim().toLowerCase();
  for (let i = 0; i < all.length; i++) {
    if (String(all[i].id || '').trim().toLowerCase() === t) return all[i];
  }
  return null;
}

// ===================== HELPERS =====================
function parseBody_(e) {
  if (e && e.postData && e.postData.contents) {
    try { return JSON.parse(e.postData.contents); } catch (_) { /* fall through to form params */ }
  }
  return (e && e.parameter) || {};
}

/** Normalizes text for matching: Unicode NFC, single spaces, lower case. */
function norm_(s) { return String(s == null ? '' : s).normalize('NFC').replace(/\s+/g, ' ').trim().toLowerCase(); }

/**
 * Turns scanned QR text into a roster person. Accepts the cadet's full NAME (current cards)
 * or the roster ID (older cards). Returns {id, name} or {code, message}.
 * Attendance rows still store the roster ID, so your records stay keyed by ID.
 */
function resolveScan_(raw) {
  const text = String(raw || '').split('|')[0].replace(/\s+/g, ' ').trim();
  if (!text || text.length > 80) return { code: 'INVALID_QR', message: 'Unrecognized QR code.' };
  const cfg = supabaseConfig_();
  if (!cfg) return { code: 'NOT_CONFIGURED', message: 'Database is not configured.' };
  const rows = supabaseRequest_(cfg, 'get', '/rest/v1/cadets?select=id,name') || [];
  const t = norm_(text);
  const pick = function (r) { return { id: String(r.id).trim(), name: String(r.name).trim() }; };

  const byId = rows.filter(function (r) { return String(r.id || '').trim() && norm_(r.id) === t; });
  if (byId.length) return pick(byId[0]);

  const byName = rows.filter(function (r) { return String(r.id || '').trim() && norm_(r.name) === t; });
  if (byName.length === 1) return pick(byName[0]);
  if (byName.length > 1) return { code: 'AMBIGUOUS', message: 'More than one cadet is named ' + text + '. See your officer.' };

  const asId = sanitizeId_(text);
  if (!CONFIG.REQUIRE_ROSTER && asId) return { id: asId, name: '' };
  return { code: 'NOT_REGISTERED', message: text + ' is not registered.' };
}

/** Accepts "2024-0001" or "2024-0001|Juan Dela Cruz". Only safe characters allowed (blocks formula injection). */
function sanitizeId_(raw) {
  if (!raw) return '';
  const id = String(raw).split('|')[0].trim();
  return /^[A-Za-z0-9._\-]{1,40}$/.test(id) ? id : '';
}

/**
 * Scanner password: add a Script Property named SCAN_PASSWORD (Project Settings > Script properties).
 * Staff type it once on the scanner; the server answers with a session token that lasts up to 6 hours.
 * The password is never written in the web pages, so a leaked link alone cannot record attendance.
 * If no password is set the scanner stays LOCKED (set CONFIG.REQUIRE_PASSWORD to false to allow an open scanner).
 */
function scanPassword_() {
  const p = PropertiesService.getScriptProperties();
  return String(p.getProperty('SCAN_PASSWORD') || p.getProperty('SCAN_PIN') || '').trim();   // SCAN_PIN = the old name, still accepted
}

function isAuthorized_(token) {
  if (!scanPassword_()) return !CONFIG.REQUIRE_PASSWORD;
  return !!token && !!CacheService.getScriptCache().get('scan_tok_' + token);
}

function scannerLogin_(pin) {
  const expected = scanPassword_();
  if (!expected) {
    if (CONFIG.REQUIRE_PASSWORD) {
      return { success: false, code: 'NOT_CONFIGURED', message: 'Scanner password is not set. Add SCAN_PASSWORD in Script Properties.' };
    }
    return { success: true, code: 'OK', token: '', open: true };
  }
  pin = String(pin || '').trim();
  if (!pin) return { success: false, code: 'PIN_REQUIRED', message: 'Enter the password.' };   // not counted as a wrong guess
  const cache = CacheService.getScriptCache();
  const fails = parseInt(cache.get('scan_fails') || '0', 10);
  if (fails >= CONFIG.PIN_MAX_FAILS) {
    return { success: false, code: 'LOCKED', message: 'Too many wrong passwords. Try again in 15 minutes.' };
  }
  if (pin !== expected) {
    cache.put('scan_fails', String(fails + 1), 900);   // blocks password guessing for 15 minutes
    return { success: false, code: 'UNAUTHORIZED', message: 'Wrong password.' };
  }
  const token = Utilities.getUuid();
  cache.put('scan_tok_' + token, '1', CONFIG.PIN_SESSION_SECONDS);
  return { success: true, code: 'OK', token: token };
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ===================== SCORE (set on the scanner AFTER the scan) =====================
/** body: {action:'set_score', id, score: 5|4, key}. Only works for a cadet who already scanned in today; Late stays 3. */
function setScore_(body) {
  if (!isAuthorized_(body.key)) return { success: false, code: 'UNAUTHORIZED', message: 'Scanner locked. Enter the password again.' };
  const score = Number(body.score);
  if (score !== CONFIG.SCORE_PERFECT && score !== CONFIG.SCORE_VIOLATION) {
    return { success: false, code: 'BAD_SCORE', message: 'Score must be ' + CONFIG.SCORE_PERFECT + ' or ' + CONFIG.SCORE_VIOLATION + '.' };
  }
  const id = sanitizeId_(body.id);
  if (!id) return { success: false, code: 'INVALID_QR', message: 'Unrecognized cadet.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const cfg = supabaseConfig_();
    if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Database is not configured.' };
    const today = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
    const found = findTodayAttendance_(cfg, id, today);
    const cadet = lookupCadet_(cfg, id);
    const name = (cadet && cadet.name) || id;
    if (!found) return { success: false, code: 'NO_TIME_IN', id: id, name: name, message: 'Scan the QR first. ' + name + ' has no Time-In today.' };
    if (/late/i.test(found.status)) return { success: false, code: 'LATE_LOCKED', id: id, name: name, message: 'Late arrivals are always scored ' + CONFIG.SCORE_LATE + '.' };
    supabaseRequest_(cfg, 'patch', '/rest/v1/attendance?cadet_id=eq.' + encodeURIComponent(id) + '&att_date=eq.' + encodeURIComponent(today), {
      score: String(score)
    }, { Prefer: 'return=minimal' });
    return { success: true, code: 'OK', action: 'SCORE_SET', id: id, name: name, score: score };
  } finally {
    lock.releaseLock();
  }
}

// ===================== PUBLIC CADET SEARCH =====================
/** Used by the cadet QR page. Returns at most 8 matches and never the full roster. */
function publicSearch_(q) {
  q = String(q || '').replace(/\s+/g, ' ').trim().toLowerCase();
  if (q.length < 3) return { success: false, code: 'SHORT', message: 'Type at least 3 letters.' };
  const cfg = supabaseConfig_();
  if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Database is not configured.' };
  const words = q.split(' ');
  const longest = words.slice().sort(function (a, b) { return b.length - a.length; })[0];
  const people = [];
  const seen = {};

  const cadets = supabaseRequest_(cfg, 'get', '/rest/v1/cadets?select=id,name&name=ilike.*' + encodeURIComponent(longest) + '*&order=id.asc&limit=60') || [];
  for (let i = 0; i < cadets.length && people.length < 8; i++) {
    const id = String(cadets[i].id || '').trim(), name = String(cadets[i].name || '').trim();
    if (!id || !name) continue;
    const lower = name.toLowerCase();
    if (words.every(function (w) { return lower.indexOf(w) !== -1; })) {
      seen[lower] = true;
      people.push({ id: id, name: name });
    }
  }
  if (people.length < 8) {
    try {
      const res = supabaseRequest_(cfg, 'get', '/rest/v1/cadet_grades?select=nr,name&name=ilike.*' + encodeURIComponent(longest) + '*&limit=60') || [];
      for (let i = 0; i < res.length && people.length < 8; i++) {
        const nm = String(res[i].name || '').trim();
        const lower = nm.toLowerCase();
        if (!nm || seen[lower]) continue;
        if (words.every(function (w) { return lower.indexOf(w) !== -1; })) {
          seen[lower] = true;
          people.push({ id: String(res[i].nr || 'CADET'), name: nm });
        }
      }
    } catch (_) {}
  }
  return { success: true, code: 'OK', people: people };
}

// ===================== ADMIN API (manage the Roster) =====================
// Used by admin.html. Protected by the ADMIN_KEY Script Property (Project Settings > Script properties).
// Every call is a POST: {"action":"admin_list|admin_add|admin_delete|admin_sync", "adminKey":"...", ...}
const ADMIN = { QR_PX: 180, ROW_HEIGHT: 190, COL_WIDTH: 190, MAX_BATCH: 200, MAX_FAILS: 10 };
const ID_RE = /^[A-Za-z0-9._\-]{1,40}$/;

function handleAdmin_(body) {
  const cfg = supabaseConfig_();
  if (!cfg) {
    return { success: false, code: 'NOT_CONFIGURED', message: 'Supabase is not configured in Script Properties.' };
  }
  const token = String(body.accessToken || '').trim();
  if (!token) {
    return { success: false, code: 'UNAUTHORIZED', message: 'Please sign in with Google.' };
  }
  const auth = verifySupabaseGoogleAdmin_(cfg, token);
  if (!auth.ok) {
    return { success: false, code: 'UNAUTHORIZED', message: auth.message };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    switch (body.action) {
      case 'admin_list':            return adminList_();
      case 'admin_add':             return adminAdd_(body);
      case 'admin_add_cadets':      return adminAddCadets_(body);
      case 'admin_delete':          return adminDelete_(body);
      case 'admin_sync':            return adminSync_();
      case 'admin_set_platoon':     return adminSetPlatoon_(body);
      case 'admin_attendance':      return adminAttendance_(body);
      case 'admin_att_edit':        return adminAttEdit_(body);
      case 'admin_sync_supabase':   return adminSyncSupabase_();
      case 'admin_get_site_data':   return adminGetSiteData_();
      case 'admin_save_platoons':   return adminSavePlatoons_(body);
      case 'admin_save_org':        return adminSaveOrg_(body);
      case 'admin_save_activities': return adminSaveActivities_(body);
      case 'admin_get_grades':      return adminGetGrades_(body);
      case 'admin_save_grades':     return adminSaveGrades_(body);
      case 'admin_generate_gsheet': return adminGenerateGsheet_(body);
      default: return { success: false, code: 'BAD_ACTION', message: 'Unknown action: ' + body.action };
    }
  } finally {
    lock.releaseLock();
  }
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
  if (!email) {
    return { ok: false, message: 'Invalid Supabase user session.' };
  }

  // Check Supabase public.admin_users table
  const allowed = supabaseRequest_(cfg, 'get', '/rest/v1/admin_users?email=eq.' + encodeURIComponent(email) + '&select=email') || [];
  if (!allowed.length) {
    return { ok: false, message: 'Access denied for ' + email + '. Ask the Unit Admin to add your Gmail to Supabase admin_users.' };
  }
  cache.put('adm_ok_' + tokHash, email, 300);
  return { ok: true, email: email };
}

function adminList_() {
  const cfg = supabaseConfig_();
  if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Database is not configured in Script Properties.' };
  const dbCadets = supabaseRequest_(cfg, 'get', '/rest/v1/cadets?select=id,name,platoon&order=id.asc') || [];
  const people = dbCadets.map(function (c) {
    return { id: String(c.id || '').trim(), name: String(c.name || '').trim(), platoon: String(c.platoon || '').trim() };
  }).filter(function (p) { return p.id && p.name; });
  return { success: true, code: 'OK', people: people, supabaseConfigured: true };
}

/** Legacy alias: delegates to unified Supabase-only adminAddCadets_. */
function adminAdd_(body) {
  return adminAddCadets_(body);
}

function adminAddCadets_(body) {
  const cfg = supabaseConfig_();
  if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Supabase is not configured in Script Properties.' };
  const list = body.people;
  if (!Array.isArray(list) || !list.length) {
    return { success: false, code: 'NO_DATA', message: 'Nothing to add.' };
  }
  if (list.length > ADMIN.MAX_BATCH) {
    return { success: false, code: 'TOO_MANY', message: 'Add at most ' + ADMIN.MAX_BATCH + ' people at a time.' };
  }

  const sem = body.semester === '2nd' ? '2nd' : '1st';
  const ay = cleanName_(body.ay || '2026-2027').slice(0, 20) || '2026-2027';
  const sessionCount = Math.max(1, Math.min(20, Number(body.sessionCount) || 8));

  // Read existing cadets from Supabase (primary source of truth)
  const dbCadets = supabaseRequest_(cfg, 'get', '/rest/v1/cadets?select=id,name,platoon') || [];
  const existingIds = new Set();
  const existingNames = new Set();
  const year = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy');
  let maxSeq = 0;
  const seqRe = new RegExp('^' + year + '-(\\d+)$');

  dbCadets.forEach(function (c) {
    const id = String(c.id || '').trim();
    const nm = cleanName_(c.name || '').toLowerCase();
    if (id) {
      existingIds.add(id.toLowerCase());
      const m = id.match(seqRe);
      if (m) maxSeq = Math.max(maxSeq, Number(m[1]));
    }
    if (nm) existingNames.add(nm);
  });

  // Also check Google Sheet roster for IDs/names/maxSeq if accessible
  let ros = null;
  try {
    ros = rosterSheet_();
    maxSeq = Math.max(maxSeq, rosterMaxSeq_(ros, year));
    const rLast = lastDataRow_(ros);
    if (rLast >= 2) {
      ros.getRange(2, 1, rLast - 1, 2).getDisplayValues().forEach(function (r) {
        const rid = String(r[0] || '').trim();
        const rnm = cleanName_(r[1] || '').toLowerCase();
        if (rid) existingIds.add(rid.toLowerCase());
        if (rnm) existingNames.add(rnm);
      });
    }
  } catch (e) {
    ros = null;
  }

  // Check existing grades for this semester to avoid duplicate grade rows & compute next nr/sort_order
  const dbGrades = supabaseRequest_(cfg, 'get', '/rest/v1/cadet_grades?semester=eq.' + sem + '&select=name,nr,sort_order&order=sort_order.asc,id.asc') || [];
  const gradeNames = new Set();
  let maxSort = 0, maxNr = 0;
  dbGrades.forEach(function (g) {
    const nm = cleanName_(g.name || '').toLowerCase();
    if (nm) gradeNames.add(nm);
    if (Number(g.sort_order) > maxSort) maxSort = Number(g.sort_order);
    const nVal = Number(g.nr);
    if (isFinite(nVal) && nVal > maxNr) maxNr = nVal;
  });
  if (maxNr < dbGrades.length) maxNr = dbGrades.length;

  const added = [], skipped = [], failed = [];
  const cadetRows = [], gradeRowsToInsert = [];

  list.forEach(function (p) {
    const name = cleanName_(p && p.name);
    if (!name) { skipped.push({ name: String((p && p.name) || ''), reason: 'Empty name' }); return; }
    if (existingNames.has(name.toLowerCase())) {
      skipped.push({ name: name, reason: 'Duplicate name (already in roster)' });
      return;
    }
    let id = String((p && p.id) || '').trim();
    if (id) {
      if (!ID_RE.test(id)) { skipped.push({ name: name, reason: 'Invalid ID "' + id + '"' }); return; }
      if (existingIds.has(id.toLowerCase())) {
        skipped.push({ name: name, reason: 'Duplicate ID (' + id + ')' });
        return;
      }
    } else {
      do { maxSeq++; id = year + '-' + pad4_(maxSeq); } while (existingIds.has(id.toLowerCase()));
    }
    const platoon = cleanName_((p && p.platoon) || '').slice(0, 40);
    existingIds.add(id.toLowerCase());
    existingNames.add(name.toLowerCase());

    cadetRows.push({ id: id, name: name, platoon: platoon });
    if (!gradeNames.has(name.toLowerCase())) {
      gradeNames.add(name.toLowerCase());
      maxNr++;
      maxSort++;
      const attArr = [], demArr = [];
      for (let k = 0; k < sessionCount; k++) { attArr.push(false); demArr.push(1); }
      gradeRowsToInsert.push({
        semester: sem,
        nr: String(maxNr),
        name: name,
        designation: platoon,
        gender: '',
        course: '',
        attendance: attArr,
        demerit: demArr,
        midterm: '',
        endterm: '',
        sort_order: maxSort
      });
    }
    added.push({ id: id, name: name, platoon: platoon });
  });

  if (!added.length) {
    return { success: true, code: 'OK', added: [], skipped: skipped, failed: failed, sheetError: '' };
  }

  // Save to Database (public.cadets + public.cadet_grades)
  try {
    supabaseRequest_(cfg, 'post', '/rest/v1/cadets?on_conflict=id', cadetRows, { Prefer: 'resolution=merge-duplicates,return=minimal' });
    if (gradeRowsToInsert.length) {
      supabaseRequest_(cfg, 'post', '/rest/v1/cadet_grades', gradeRowsToInsert, { Prefer: 'return=minimal' });
    }
  } catch (dbErr) {
    added.forEach(function (a) { failed.push({ name: a.name, reason: 'Database error: ' + dbErr.message }); });
    return { success: false, code: 'DB_ERROR', message: 'Database save failed: ' + dbErr.message, added: [], skipped: skipped, failed: failed };
  }

  return { success: true, code: 'OK', added: added, skipped: skipped, failed: failed };
}

/** body.id = ID to remove from Database Roster (+ optionally Attendance). */
function adminDelete_(body) {
  const cfg = supabaseConfig_();
  if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Database is not configured in Script Properties.' };
  const id = String(body.id || '').trim();
  if (!id) return { success: false, code: 'NO_ID', message: 'No ID given.' };
  const found = supabaseRequest_(cfg, 'get', '/rest/v1/cadets?id=eq.' + encodeURIComponent(id) + '&select=id,name&limit=1') || [];
  if (!found.length) return { success: false, code: 'NOT_FOUND', message: 'ID ' + id + ' is not in the Roster.' };
  const name = String(found[0].name || '').trim();
  supabaseRequest_(cfg, 'delete', '/rest/v1/cadets?id=eq.' + encodeURIComponent(id), undefined, { Prefer: 'return=minimal' });

  let historyDeleted = 0;
  if (body.deleteHistory) {
    const attRows = supabaseRequest_(cfg, 'get', '/rest/v1/attendance?cadet_id=eq.' + encodeURIComponent(id) + '&select=id') || [];
    historyDeleted = attRows.length;
    if (historyDeleted) {
      supabaseRequest_(cfg, 'delete', '/rest/v1/attendance?cadet_id=eq.' + encodeURIComponent(id), undefined, { Prefer: 'return=minimal' });
    }
  }
  return { success: true, code: 'OK', deleted: { id: id, name: name }, historyDeleted: historyDeleted };
}

function adminSync_() {
  return { success: true, code: 'OK', filledIds: 0, qrRows: 0, message: 'Database is the single source of truth.' };
}

/**
 * Bonus: type a Full Name straight into the Roster tab and the ID + QR code fill themselves.
 * "onEdit" is a simple trigger - it works automatically, no setup needed.
 */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sh = e.range.getSheet();
    if (sh.getName() !== CONFIG.ROSTER_SHEET) return;
    const first = Math.max(e.range.getRow(), 2);
    const last = Math.min(e.range.getRow() + e.range.getNumRows() - 1, first + ADMIN.MAX_BATCH);
    if (last < first) return;
    const year = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy');
    let seq = rosterMaxSeq_(sh, year);
    const existing = rosterIdSet_(sh);
    for (let r = first; r <= last; r++) {
      const v = sh.getRange(r, 1, 1, 2).getDisplayValues()[0];
      let id = String(v[0]).trim();
      const name = cleanName_(v[1]);
      if (!id && !name) continue;
      if (!id) {
        do { seq++; id = year + '-' + pad4_(seq); } while (existing.has(id.toLowerCase()));
        existing.add(id.toLowerCase());
        sh.getRange(r, 1).setNumberFormat('@').setValue(id);
      }
      if (!sh.getRange(r, 3).getFormula()) {
        sh.getRange(r, 3).setFormula(qrFormula_(r));
        sh.setRowHeight(r, ADMIN.ROW_HEIGHT);
      }
    }
  } catch (err) { /* never block the user's edit */ }
}

// ---- admin helpers ----
function rosterSheet_() {
  const ros = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.ROSTER_SHEET);
  if (!ros) throw new Error('Roster sheet not found. Run setup() first.');
  return ros;
}

/** Last row that has an ID or a name (ignores stray QR formulas dragged further down). */
function lastDataRow_(ros) {
  const last = ros.getLastRow();
  if (last < 2) return 1;
  const vals = ros.getRange(2, 1, last - 1, 2).getDisplayValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]).trim() || String(vals[i][1]).trim()) return i + 2;
  }
  return 1;
}

function rosterIdSet_(ros) {
  const set = new Set();
  const last = lastDataRow_(ros);
  if (last >= 2) {
    ros.getRange(2, 1, last - 1, 1).getDisplayValues().forEach(function (r) {
      const id = String(r[0]).trim().toLowerCase();
      if (id) set.add(id);
    });
  }
  return set;
}

/** Highest N among existing IDs shaped like "<year>-N". New IDs continue from here. */
function rosterMaxSeq_(ros, year) {
  const re = new RegExp('^' + year + '-(\\d+)$');
  let max = 0;
  const last = lastDataRow_(ros);
  if (last >= 2) {
    ros.getRange(2, 1, last - 1, 1).getDisplayValues().forEach(function (r) {
      const m = re.exec(String(r[0]).trim());
      if (m) max = Math.max(max, parseInt(m[1], 10));
    });
  }
  return max;
}

function writeRosterRow_(ros, row, id, name, platoon) {
  ros.getRange(row, 1, 1, 2).setNumberFormat('@').setValues([[id, name]]);
  ros.getRange(row, 3).setFormula(qrFormula_(row));
  if (platoon !== undefined) ros.getRange(row, 4).setNumberFormat('@').setValue(platoon);
  ros.setRowHeight(row, ADMIN.ROW_HEIGHT);
}

// ---- Platoon, Attendance & Grades, and Supabase Hybrid Mirror ----
function adminSetPlatoon_(body) {
  const cfg = supabaseConfig_();
  if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Database is not configured in Script Properties.' };
  const id = String(body.id || '').trim();
  const platoon = cleanName_(body.platoon || '').slice(0, 40);
  if (!id) return { success: false, code: 'NO_ID', message: 'No ID given.' };
  const found = supabaseRequest_(cfg, 'get', '/rest/v1/cadets?id=eq.' + encodeURIComponent(id) + '&select=id,name&limit=1') || [];
  if (!found.length) return { success: false, code: 'NOT_FOUND', message: 'Cadet ID not found.' };
  supabaseRequest_(cfg, 'patch', '/rest/v1/cadets?id=eq.' + encodeURIComponent(id), { platoon: platoon }, { Prefer: 'return=minimal' });
  return { success: true, code: 'OK', id: id, platoon: platoon };
}

function adminAttendance_(body) {
  const cfg = supabaseConfig_();
  if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Database is not configured in Script Properties.' };
  const from = String(body.dateFrom || '').trim();
  const to = String(body.dateTo || '').trim();
  const today = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  let q = '/rest/v1/attendance?select=*&order=att_date.desc,id.desc';
  if (from) q += '&att_date=gte.' + encodeURIComponent(from);
  if (to) q += '&att_date=lte.' + encodeURIComponent(to);
  const rows = supabaseRequest_(cfg, 'get', q) || [];
  const records = rows.map(function (r) {
    return {
      row: r.id,
      id: String(r.cadet_id || '').trim(),
      name: String(r.cadet_name || '').trim(),
      platoon: String(r.platoon || '').trim(),
      date: String(r.att_date || '').trim(),
      timeIn: String(r.time_in || '').trim(),
      status: String(r.status || '').trim(),
      timeOut: String(r.time_out || '').trim(),
      score: String(r.score || '').trim()
    };
  });
  return { success: true, code: 'OK', today: today, records: records, supabaseConfigured: true };
}

function adminAttEdit_(body) {
  const cfg = supabaseConfig_();
  if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Database is not configured in Script Properties.' };
  const rowId = parseInt(body.row, 10);
  const status = cleanName_(body.status || '').slice(0, 30);
  const timeIn = String(body.timeIn || '').trim().slice(0, 20);
  const timeOut = String(body.timeOut || '').trim().slice(0, 20);
  const score = String(body.score === undefined ? '' : body.score).trim().slice(0, 10);
  if (rowId > 0) {
    supabaseRequest_(cfg, 'patch', '/rest/v1/attendance?id=eq.' + rowId, {
      time_in: timeIn, status: status, time_out: timeOut, score: score
    }, { Prefer: 'return=minimal' });
    return { success: true, code: 'OK' };
  }
  const id = String(body.id || '').trim();
  const date = String(body.date || '').trim();
  if (!id || !date) return { success: false, code: 'BAD_ROW', message: 'Invalid attendance row.' };
  const cadet = lookupCadet_(cfg, id);
  const name = (cadet && cadet.name) || cleanName_(body.name || '');
  const platoon = (cadet && cadet.platoon) || '';
  supabaseUpsert_(cfg, 'attendance', 'cadet_id,att_date', [{
    cadet_id: id, cadet_name: name, platoon: platoon, att_date: date,
    time_in: timeIn, status: status, time_out: timeOut, score: score
  }]);
  return { success: true, code: 'OK' };
}

function supabaseConfig_() {
  const p = PropertiesService.getScriptProperties();
  const url = String(p.getProperty('SUPABASE_URL') || '').trim().replace(/\/+$/, '');
  const key = String(p.getProperty('SUPABASE_SERVICE_ROLE_KEY') || '').trim();
  return (url && key) ? { url: url, key: key } : null;
}

function supabaseUpsert_(cfg, table, conflictCol, rows) {
  if (!rows.length) return 0;
  let total = 0;
  for (let i = 0; i < rows.length; i += 200) {
    const chunk = rows.slice(i, i + 200);
    const hdrs = {
      apikey: cfg.key,
      Prefer: 'resolution=merge-duplicates,return=minimal'
    };
    if (!/^sb_/.test(cfg.key)) hdrs.Authorization = 'Bearer ' + cfg.key;
    const res = UrlFetchApp.fetch(cfg.url + '/rest/v1/' + table + '?on_conflict=' + encodeURIComponent(conflictCol), {
      method: 'post',
      contentType: 'application/json',
      headers: hdrs,
      payload: JSON.stringify(chunk),
      muteHttpExceptions: true
    });
    if (res.getResponseCode() >= 300) {
      throw new Error('Supabase ' + table + ' error (' + res.getResponseCode() + '): ' + res.getContentText());
    }
    total += chunk.length;
  }
  return total;
}

function adminSyncSupabase_() {
  const cfg = supabaseConfig_();
  if (!cfg) {
    return { success: false, code: 'NOT_CONFIGURED', message: 'Set SUPABASE_URL and SUPABASE_SERVICE_ROLE_KEY in Apps Script Project Settings -> Script Properties.' };
  }
  const ros = rosterSheet_();
  const rLast = lastDataRow_(ros);
  const cadets = [];
  const platoonById = {};
  if (rLast >= 2) {
    ros.getRange(2, 1, rLast - 1, 4).getDisplayValues().forEach(function (r) {
      const id = String(r[0]).trim();
      const name = String(r[1]).trim();
      const platoon = String(r[3] || '').trim();
      if (id && name) {
        platoonById[id] = platoon;
        cadets.push({ id: id, name: name, platoon: platoon });
      }
    });
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const att = ss.getSheetByName(CONFIG.ATTENDANCE_SHEET);
  const attMap = {};
  if (att && att.getLastRow() >= 2) {
    att.getRange(2, 1, att.getLastRow() - 1, 7).getDisplayValues().forEach(function (r) {
      const cid = String(r[0]).trim();
      const dt = String(r[2]).trim();
      if (cid && dt) {
        attMap[cid + '|' + dt] = {
          cadet_id: cid,
          cadet_name: String(r[1] || '').trim(),
          platoon: platoonById[cid] || '',
          att_date: dt,
          time_in: String(r[3] || '').trim(),
          status: String(r[4] || '').trim(),
          time_out: String(r[5] || '').trim(),
          score: String(r[6] || '').trim()
        };
      }
    });
  }
  const attRows = Object.keys(attMap).map(function (k) { return attMap[k]; });
  const cCount = supabaseUpsert_(cfg, 'cadets', 'id', cadets);
  const aCount = supabaseUpsert_(cfg, 'attendance', 'cadet_id,att_date', attRows);
  return { success: true, code: 'OK', cadetsSynced: cCount, attendanceSynced: aCount };
}

function supabaseRequest_(cfg, method, path, payload, extraHeaders) {
  const hdrs = Object.assign({ apikey: cfg.key }, extraHeaders || {});
  if (!/^sb_/.test(cfg.key)) hdrs.Authorization = 'Bearer ' + cfg.key;
  const opts = { method: method, contentType: 'application/json', headers: hdrs, muteHttpExceptions: true };
  if (payload !== undefined) opts.payload = JSON.stringify(payload);
  const res = UrlFetchApp.fetch(cfg.url + path, opts);
  if (res.getResponseCode() >= 300) {
    throw new Error('Supabase error (' + res.getResponseCode() + '): ' + res.getContentText());
  }
  const txt = res.getContentText();
  return txt ? JSON.parse(txt) : null;
}

function adminGetSiteData_() {
  const cfg = supabaseConfig_();
  if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Supabase is not configured in Script Properties.' };
  const platoons = supabaseRequest_(cfg, 'get', '/rest/v1/platoons?select=*&order=sort_order.asc,id.asc') || [];
  const orgNodes = supabaseRequest_(cfg, 'get', '/rest/v1/org_nodes?select=*&order=sort_order.asc,id.asc') || [];
  const activities = supabaseRequest_(cfg, 'get', '/rest/v1/activities?select=*&order=sort_order.asc,id.desc') || [];
  return { success: true, code: 'OK', platoons: platoons, orgNodes: orgNodes, activities: activities };
}

function adminSavePlatoons_(body) {
  const cfg = supabaseConfig_();
  if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Supabase is not configured in Script Properties.' };
  const list = Array.isArray(body.platoons) ? body.platoons : [];
  supabaseRequest_(cfg, 'delete', '/rest/v1/platoons?id=gt.0', undefined, { Prefer: 'return=minimal' });
  const rows = list.map(function (p, i) {
    const sgt = cleanName_(p.sergeant !== undefined ? p.sergeant : (String(p.area || '').indexOf('SGT:') === 0 ? String(p.area).slice(4) : '')).slice(0, 80);
    return {
      company: cleanName_(p.company || 'Alpha').slice(0, 40) || 'Alpha',
      name: cleanName_(p.name || 'Platoon').slice(0, 80) || 'Platoon',
      leader: cleanName_(p.leader || '').slice(0, 80),
      area: 'SGT:' + sgt,
      members: Array.isArray(p.members) ? p.members.map(cleanName_).filter(Boolean) : [],
      sort_order: i + 1
    };
  });
  if (rows.length) {
    supabaseRequest_(cfg, 'post', '/rest/v1/platoons', rows, { Prefer: 'return=minimal' });
  }
  return { success: true, code: 'OK', saved: rows.length };
}

function adminSaveOrg_(body) {
  const cfg = supabaseConfig_();
  if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Supabase is not configured in Script Properties.' };
  const list = Array.isArray(body.orgNodes) ? body.orgNodes : [];
  supabaseRequest_(cfg, 'delete', '/rest/v1/org_nodes?id=gt.0', undefined, { Prefer: 'return=minimal' });
  const rows = list.map(function (o, i) {
    const photo = String(o.photo_url || '').trim();
    const safePhoto = (/^data:image\/(png|jpeg|webp);base64,/i.test(photo) || /^https?:\/\//i.test(photo) || /^\/assets\//i.test(photo)) ? photo : '';
    return {
      chart: o.chart === 'meta' ? 'meta' : (o.chart === 'corps' ? 'corps' : 'instructors'),
      tier: String(o.tier || '').indexOf('top') === 0 ? (o.has_label ? 'top_lbl' : 'top') : (o.has_label ? 'staff_lbl' : 'staff'),
      role: cleanName_(o.role || '').slice(0, 80),
      name: cleanName_(o.name || '').slice(0, 80),
      sub: cleanName_(o.sub || '').slice(0, 80),
      photo_url: safePhoto,
      sort_order: i + 1
    };
  }).filter(function (r) { return r.role || r.name; });
  if (rows.length) {
    supabaseRequest_(cfg, 'post', '/rest/v1/org_nodes', rows, { Prefer: 'return=minimal' });
  }
  return { success: true, code: 'OK', saved: rows.length };
}

function adminSaveActivities_(body) {
  const cfg = supabaseConfig_();
  if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Supabase is not configured in Script Properties.' };
  const list = Array.isArray(body.activities) ? body.activities : [];
  supabaseRequest_(cfg, 'delete', '/rest/v1/activities?id=gt.0', undefined, { Prefer: 'return=minimal' });
  const rows = list.map(function (a, i) {
    const photo = String(a.photo_url || '').trim();
    const safePhoto = (/^data:image\/(png|jpeg|webp);base64,/i.test(photo) || /^https?:\/\//i.test(photo) || /^\/assets\//i.test(photo)) ? photo : '';
    const fb = String(a.fb_url || '').trim();
    const safeFb = /^https?:\/\//i.test(fb) ? fb : '';
    return {
      title: cleanName_(a.title || '').slice(0, 140),
      event_date: cleanName_(a.event_date || '').slice(0, 40),
      summary: String(a.summary || '').replace(/\s+/g, ' ').trim().slice(0, 400),
      photo_url: safePhoto,
      fb_url: safeFb,
      sort_order: i + 1
    };
  }).filter(function (r) { return r.title; });
  if (rows.length) {
    supabaseRequest_(cfg, 'post', '/rest/v1/activities', rows, { Prefer: 'return=minimal' });
  }
  return { success: true, code: 'OK', saved: rows.length };
}

function adminGetGrades_(body) {
  const cfg = supabaseConfig_();
  if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Supabase is not configured in Script Properties.' };
  const sem = body.semester === '2nd' ? '2nd' : '1st';
  const cfgs = supabaseRequest_(cfg, 'get', '/rest/v1/grade_config?semester=eq.' + sem + '&select=*') || [];
  const rows = supabaseRequest_(cfg, 'get', '/rest/v1/cadet_grades?semester=eq.' + sem + '&select=*&order=sort_order.asc,id.asc') || [];
  return { success: true, code: 'OK', semester: sem, config: cfgs[0] || null, rows: rows };
}

function adminSaveGrades_(body) {
  const cfg = supabaseConfig_();
  if (!cfg) return { success: false, code: 'NOT_CONFIGURED', message: 'Supabase is not configured in Script Properties.' };
  const sem = body.semester === '2nd' ? '2nd' : '1st';
  const ay = cleanName_(body.ay || '2026-2027').slice(0, 20) || '2026-2027';
  const dates = Array.isArray(body.dates) ? body.dates.slice(0, 8).map(function (d) { return String(d || '').trim().slice(0, 20); }) : [];
  const sessionTypes = Array.isArray(body.sessionTypes) ? body.sessionTypes.slice(0, 8).map(function (s) { return cleanName_(s || '').slice(0, 60); }) : [];
  supabaseRequest_(cfg, 'post', '/rest/v1/grade_config?on_conflict=semester', [{
    semester: sem, ay: ay, dates: dates, session_types: sessionTypes
  }], { Prefer: 'resolution=merge-duplicates,return=minimal' });

  const list = Array.isArray(body.rows) ? body.rows : [];
  supabaseRequest_(cfg, 'delete', '/rest/v1/cadet_grades?semester=eq.' + sem, undefined, { Prefer: 'return=minimal' });
  const rows = list.map(function (r, i) {
    return {
      semester: sem,
      nr: String(r.nr || '').trim().slice(0, 20),
      name: cleanName_(r.name || '').slice(0, 100),
      designation: cleanName_(r.designation || '').slice(0, 60),
      gender: cleanName_(r.gender || '').slice(0, 20),
      course: cleanName_(r.course || '').slice(0, 40),
      attendance: Array.isArray(r.attendance) ? r.attendance.slice(0, 8).map(function (v) { return !!v; }) : [],
      demerit: Array.isArray(r.demerit) ? r.demerit.slice(0, 8).map(function (v) { var n = Number(v); return isNaN(n) ? 5 : n; }) : [],
      midterm: String(r.midterm === undefined ? '' : r.midterm).trim().slice(0, 16),
      endterm: String(r.endterm === undefined ? '' : r.endterm).trim().slice(0, 16),
      sort_order: i + 1
    };
  }).filter(function (r) { return r.name; });
  for (let i = 0; i < rows.length; i += 200) {
    supabaseRequest_(cfg, 'post', '/rest/v1/cadet_grades', rows.slice(i, i + 200), { Prefer: 'return=minimal' });
  }
  return { success: true, code: 'OK', saved: rows.length };
}

const GRADE_TEMPLATE_ID = '1oDiyQqBheCL5c02TQCZf2mEdhpWYtK4PTa9VlIqeFx4';

function colLetter_(zeroIdx) {
  let s = '', n = zeroIdx;
  while (n >= 0) {
    s = String.fromCharCode((n % 26) + 65) + s;
    n = Math.floor(n / 26) - 1;
  }
  return s;
}

function adminGenerateGsheet_(body) {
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
      message: 'Template file (' + GRADE_TEMPLATE_ID + ') is still an .XLSX file, not a native Google Sheet. Open it in Google Sheets, click File -> Save as Google Sheets, and update GRADE_TEMPLATE_ID in Code.gs.'
    };
  }

  const ws1 = ss.getSheetByName('TALISAY (Cadets)') || ss.getSheets()[0];
  const tplLastRow = Math.max(4, ws1.getLastRow());
  const tplCount = tplLastRow - 3;

  // Clear all old cadet input data from the copy (keep formulas in N, O, X, Y, AC, AD intact)
  ws1.getRange(4, 1, tplCount, 5).clearContent();
  ws1.getRange(4, 6, tplCount, 8).setValue(false);
  ws1.getRange(4, 16, tplCount, 8).clearContent();
  ws1.getRange(4, 27, tplCount, 2).clearContent();

  // Title & up to 8 training dates
  ws1.getRange('A1').setValue(semLabel + ' AY ' + ay);
  ws1.getRange(3, 6, 1, 8).setValues([dates]);
  ws1.getRange(3, 16, 1, 8).setValues([dates]);

  // Adjust row count to match list.length while preserving checkboxes, formatting, conditional colors, and formulas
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

  // Batch write only into input cells
  ws1.getRange(4, 1, N, 5).setValues(aeRows);
  ws1.getRange(4, 6, N, 8).setValues(attRows);
  ws1.getRange(4, 16, N, 8).setValues(demRows);
  ws1.getRange(4, 27, N, 2).setValues(examRows);

  // Update Summary & Audit ranges and formulas to match N cadets and up to 8 dates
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
  return { success: true, code: 'OK', url: ss.getUrl(), id: ss.getId(), name: newName, count: N };
}

/** QR image in column C that always follows the cadet NAME in column B of the same row. */
function qrFormula_(row) {
  return '=IMAGE("https://api.qrserver.com/v1/create-qr-code/?size=200x200&margin=10&data="&ENCODEURL(B' + row + '),4,' + ADMIN.QR_PX + ',' + ADMIN.QR_PX + ')';
}

/** Single line, max 80 chars, and no leading = + - @ (blocks spreadsheet formula injection). */
function cleanName_(s) {
  return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().replace(/^[=+\-@]+/, '').trim().slice(0, 80);
}

function pad4_(n) { return ('0000' + n).slice(-4); }

/** Handy for testing inside the editor: run once to record a Time In, then testTimeOut() after 11:00 to record a Time Out. */
function testScan() {
  Logger.log(JSON.stringify(recordScan_('2024-0001', 'IN'), null, 2));
}
function testTimeOut() {
  Logger.log(JSON.stringify(recordScan_('2024-0001', 'OUT'), null, 2));
}
/** Run once from the Apps Script editor to authorize UrlFetchApp and test Supabase sync. */
function syncSupabase() {
  Logger.log(JSON.stringify(adminSyncSupabase_(), null, 2));
}
