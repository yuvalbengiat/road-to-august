/**
 * הדרך לאוגוסט – חיבור בין האפליקציה לגיליון הזה.
 * מדביקים את כל הקובץ ב-Extensions > Apps Script, שומרים, ומפרסמים כ-Web app.
 */
const APP_URL = 'https://yuvalbengiat.github.io/road-to-august/';
const STATE = 'app_state';
const CHUNK = 45000;
const SHEET_ID = '1INT0wFhCssc3SHZ0N5SPHMSu5FFrvs4wpYWapHQfukI';
function ss_() { return SpreadsheetApp.openById(SHEET_ID); }

function stateSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(STATE);
  if (!sh) { sh = ss.insertSheet(STATE); sh.hideSheet(); }
  return sh;
}

function readAll_() {
  const sh = stateSheet_();
  const last = sh.getLastRow();
  const out = {};
  if (!last) return out;
  const rows = sh.getRange(1, 1, last, Math.max(2, sh.getLastColumn())).getValues();
  rows.forEach(function (r) {
    if (!r[0]) return;
    const txt = r.slice(1).join('');
    try { out[r[0]] = JSON.parse(txt); } catch (e) {}
  });
  return out;
}

function writeKey_(sh, key, value) {
  const txt = JSON.stringify(value);
  const parts = [];
  for (let i = 0; i < txt.length; i += CHUNK) parts.push(txt.slice(i, i + CHUNK));
  if (!parts.length) parts.push('');
  const keys = sh.getLastRow() ? sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(function (r) { return r[0]; }) : [];
  let row = keys.indexOf(key) + 1;
  if (!row) row = keys.length + 1;
  const width = Math.max(sh.getLastColumn(), parts.length + 1);
  const line = [key].concat(parts);
  while (line.length < width) line.push('');
  sh.getRange(row, 1, 1, width).setNumberFormat('@').setValues([line]);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'load') {
    return json_({ ok: true, state: readAll_(), sheetUrl: ss_().getUrl() });
  }
  const me = ScriptApp.getService().getUrl();
  const link = APP_URL + '#connect=' + encodeURIComponent(me);
  const html = '<div dir="rtl" style="font-family:Arial,sans-serif;max-width:420px;margin:40px auto;padding:0 20px;line-height:1.6">' +
    '<h2 style="margin:0 0 10px">הסקריפט פועל</h2>' +
    '<p>לחץ על הכפתור כדי לחבר את האפליקציה לגיליון במכשיר הזה. עשה את זה פעם אחת בטלפון ופעם אחת במחשב.</p>' +
    '<p><a href="' + link + '" target="_blank" style="display:inline-block;background:#121214;color:#fff;padding:12px 22px;border-radius:999px;text-decoration:none;font-weight:bold">פתח את האפליקציה</a></p>' +
    '<p style="color:#888;font-size:13px">אל תשתף את הכתובת של הדף הזה: מי שיש לו אותה יכול לקרוא ולשנות את ההתקדמות שלך.</p></div>';
  return HtmlService.createHtmlOutput(html).setTitle('הדרך לאוגוסט').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (body.action === 'save') {
      const sh = stateSheet_();
      Object.keys(body.items || {}).forEach(function (k) { writeKey_(sh, k, body.items[k]); });
      return json_({ ok: true });
    }
    if (body.action === 'ranges') {
      const ss = ss_();
      (body.data || []).forEach(function (d) {
        if (d.values && d.values.length) ss.getRange(d.range).setValues(d.values);
      });
      return json_({ ok: true });
    }
    if (body.action === 'cal') {
      const cal = CalendarApp.getDefaultCalendar();
      const ids = (body.ops || []).map(function (o) {
        try {
          if (o.op === 'delete') { const ev = cal.getEventById(o.id); if (ev) ev.deleteEvent(); return null; }
          const start = new Date(o.start), end = new Date(o.end);
          if (o.op === 'update' && o.id) {
            const ev = cal.getEventById(o.id);
            if (ev) { ev.setTitle(o.title); ev.setTime(start, end); ev.setDescription(o.desc || ''); return o.id; }
          }
          const nev = cal.createEvent(o.title, start, end, { description: o.desc || '' });
          nev.removeAllReminders();
          return nev.getId();
        } catch (err) { return o.id || null; }
      });
      return json_({ ok: true, ids: ids });
    }
    return json_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
