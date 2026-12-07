/**
 * CSI Church Devakottai app – free back end on Google Sheets.
 * Paste this whole file into Extensions > Apps Script of the church Google Sheet.
 *
 * STEP 1: change the admin password below. Admins type it in the app's Admin page.
 */
const ADMIN_PASSWORD = 'change-this-password';

/* Phone notifications: no editing here. Put the Firebase key file's text in
   Project Settings > Script Properties, with the property name FIREBASE_KEY (see SETUP.md, Part 2). */

/* ---------- nothing below needs changing ---------- */
const SHEETS = {
  data: ['key', 'value', 'updated'],                 // app content (shown to everyone)
  counts: ['key', 'count'],                          // "I'm coming" and "Praying" taps
  pending_prayers: ['id', 'time', 'name', 'request'],// waits for admin approval
  vbs_registrations: ['time', 'child', 'age', 'parent phone'], // PRIVATE: never sent to members
  quiz_scores: ['time', 'name', 'score'],
  phones: ['token', 'added']                         // phones that turned on notifications (private)
};
const PHOTO_FOLDER = 'CSI Church App Photos';

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(SHEETS[name]); sh.setFrozenRows(1); }
  return sh;
}
function rows_(name) { const v = sheet_(name).getDataRange().getValues(); v.shift(); return v; }
function out_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function isAdmin_(k) { return k && String(k) === ADMIN_PASSWORD && ADMIN_PASSWORD !== 'change-this-password'; }

function setData_(key, value) {
  const sh = sheet_('data'), vals = sh.getDataRange().getValues();
  const json = JSON.stringify(value);
  if (json.length > 49000) throw new Error('Too large for one cell: ' + key);
  for (let i = 1; i < vals.length; i++) if (vals[i][0] === key) { sh.getRange(i + 1, 2, 1, 2).setValues([[json, new Date()]]); return; }
  sh.appendRow([key, json, new Date()]);
}
function getData_() {
  const o = {};
  rows_('data').forEach(r => { if (r[0]) { try { o[r[0]] = JSON.parse(r[1]); } catch (e) {} } });
  return o;
}

/* Everyone: read the app content. Admins (with ?key=) also get pending prayers and VBS registrations. */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const d = getData_(), over = {};
  Object.keys(d).forEach(k => { if (k.indexOf('over.') === 0) over[k.slice(5)] = d[k]; });
  const counts = {}; rows_('counts').forEach(r => counts[r[0]] = Number(r[1]) || 0);
  const allScores = rows_('quiz_scores').map(r => ({ n: String(r[1]), s: Number(r[2]), t: new Date(r[0]).getTime() || 0 }));
  const scores = allScores.slice().sort((a, b) => b.s - a.s).slice(0, 10);
  const cutoff = Date.now() - 15 * 864e5; // last 2 weeks, for the weekly winner and weekly leaderboard
  const recent = allScores.filter(x => x.t >= cutoff).slice(-300);
  const res = { ok: true, church: d.church || null, services: d.services || null, over, counts, scores, recent };
  if (p.key !== undefined) {
    res.admin = isAdmin_(p.key);
    if (res.admin) {
      res.pending = rows_('pending_prayers').map(r => ({ id: String(r[0]), name: String(r[2]), en: String(r[3]), ta: String(r[3]) }));
      res.regs = rows_('vbs_registrations').map(r => ({ n: String(r[1]), a: String(r[2]), p: String(r[3]) }));
    }
  }
  return out_(res);
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents || '{}');
    const clip = (s, n) => String(s == null ? '' : s).slice(0, n || 500);
    switch (b.action) {
      // ----- anyone -----
      case 'pray': sheet_('pending_prayers').appendRow(['u' + Date.now(), new Date(), clip(b.name, 60), clip(b.text, 600)]); return out_({ ok: true });
      case 'vbs': sheet_('vbs_registrations').appendRow([new Date(), clip(b.n, 80), clip(b.a, 3), clip(b.p, 20)]); return out_({ ok: true });
      case 'score': sheet_('quiz_scores').appendRow([new Date(), clip(b.n, 40), Math.max(0, Math.min(5, Number(b.s) || 0))]); return out_({ ok: true });
      case 'subscribe': {
        const tok = clip(b.token, 400); if (!tok) return out_({ ok: false, error: 'no token' });
        const sh = sheet_('phones'), have = sh.getDataRange().getValues().some(r => r[0] === tok);
        if (!have) sh.appendRow([tok, new Date()]);
        return out_({ ok: true });
      }
      case 'count': {
        const sh = sheet_('counts'), vals = sh.getDataRange().getValues(), key = clip(b.id, 60), dlt = b.delta > 0 ? 1 : -1;
        for (let i = 1; i < vals.length; i++) if (vals[i][0] === key) { sh.getRange(i + 1, 2).setValue(Math.max(0, (Number(vals[i][1]) || 0) + dlt)); return out_({ ok: true }); }
        sh.appendRow([key, Math.max(0, dlt)]); return out_({ ok: true });
      }
    }
    // ----- admins only -----
    if (!isAdmin_(b.key)) return out_({ ok: false, error: 'wrong password' });
    switch (b.action) {
      case 'save': {
        const k = b.path === 'church' || b.path === 'services' ? b.path : 'over.' + clip(b.path, 80);
        setData_(k, b.value); return out_({ ok: true });
      }
      case 'upload': {
        const it = DriveApp.getFoldersByName(PHOTO_FOLDER), folder = it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
        const bytes = Utilities.base64Decode(String(b.data).split(',').pop());
        const file = folder.createFile(Utilities.newBlob(bytes, 'image/jpeg', clip(b.name, 80) || ('photo-' + Date.now() + '.jpg')));
        file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
        return out_({ ok: true, url: 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1200' });
      }
      case 'notify': return out_(notify_(clip(b.title, 60), clip(b.body, 200), clip(b.link, 100) || './'));
      case 'approve': case 'reject': {
        const sh = sheet_('pending_prayers'), vals = sh.getDataRange().getValues();
        for (let i = 1; i < vals.length; i++) if (String(vals[i][0]) === String(b.id)) {
          if (b.action === 'approve') {
            const d = getData_(), list = d['over.prayers'] || b.current || [];
            list.unshift({ id: String(vals[i][0]), name: String(vals[i][2]), en: String(vals[i][3]), ta: String(vals[i][3]), n: 0 });
            setData_('over.prayers', list);
          }
          sh.deleteRow(i + 1); break;
        }
        return out_({ ok: true });
      }
    }
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally { lock.releaseLock(); }
}

/* Sends one notification to every phone that turned notifications on. Free (Firebase Cloud Messaging). */
function notify_(title, body, link) {
  const keyText = PropertiesService.getScriptProperties().getProperty('FIREBASE_KEY');
  if (!keyText) return { ok: false, error: 'FIREBASE_KEY is missing in Script Properties' };
  const sa = JSON.parse(keyText);
  const sh = sheet_('phones'), rows = sh.getDataRange().getValues(); rows.shift();
  const tokens = rows.map(r => r[0]).filter(String);
  if (!tokens.length) return { ok: true, sent: 0 };
  const url = 'https://fcm.googleapis.com/v1/projects/' + sa.project_id + '/messages:send';
  const auth = 'Bearer ' + fcmToken_(sa);
  let sent = 0; const dead = [];
  for (let i = 0; i < tokens.length; i += 50) {
    const batch = tokens.slice(i, i + 50);
    const res = UrlFetchApp.fetchAll(batch.map(tok => ({
      url, method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { Authorization: auth },
      payload: JSON.stringify({ message: { token: tok,
        data: { title, body, link },
        webpush: { headers: { Urgency: 'high', TTL: '86400' }, notification: { title, body, icon: 'icon-192.png' }, fcm_options: {} } } })
    })));
    res.forEach((r, j) => { const c = r.getResponseCode(); if (c === 200) sent++; else if (c === 404 || c === 400) dead.push(batch[j]); });
  }
  // remove phones that uninstalled the app or turned notifications off
  if (dead.length) { const all = sh.getDataRange().getValues(); for (let k = all.length - 1; k >= 1; k--) if (dead.indexOf(all[k][0]) >= 0) sh.deleteRow(k + 1); }
  return { ok: true, sent };
}

/* Gets a short-lived sending permit from Google using the Firebase key. */
function fcmToken_(sa) {
  const cache = CacheService.getScriptCache(), have = cache.get('fcm');
  if (have) return have;
  const now = Math.floor(Date.now() / 1000), enc = o => Utilities.base64EncodeWebSafe(JSON.stringify(o)).replace(/=+$/, '');
  const unsigned = enc({ alg: 'RS256', typ: 'JWT' }) + '.' + enc({ iss: sa.client_email, scope: 'https://www.googleapis.com/auth/firebase.messaging', aud: 'https://oauth2.googleapis.com/token', iat: now, exp: now + 3600 });
  const sig = Utilities.base64EncodeWebSafe(Utilities.computeRsaSha256Signature(unsigned, sa.private_key)).replace(/=+$/, '');
  const r = JSON.parse(UrlFetchApp.fetch('https://oauth2.googleapis.com/token', { method: 'post', payload: { grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: unsigned + '.' + sig } }).getContentText());
  cache.put('fcm', r.access_token, 3000);
  return r.access_token;
}

/* Admin test: run this from the editor to send yourself a test notification. */
function testNotification() { Logger.log(JSON.stringify(notify_('Test', 'Notifications are working.', './'))); }

/* Optional: run once from the editor to create all the tabs and allow Drive access. */
function setup() { Object.keys(SHEETS).forEach(sheet_); DriveApp.getRootFolder(); UrlFetchApp.getRequest('https://fcm.googleapis.com'); }
