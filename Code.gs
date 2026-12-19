/**
 * Rishi weds Varsha — backend (Google Apps Script)
 * Stores RSVPs and wishes in this Google Sheet, photos in a Drive folder.
 *
 * SETUP: see README. The admin key lives in Project Settings → Script Properties as ADMIN_KEY
 * (never in this file), so the code can be shared publicly.
 */
function adminKey_() { // used to open the Guest list tab; stored in Script Properties, not in code
  return PropertiesService.getScriptProperties().getProperty('ADMIN_KEY') || '';
}
const PHOTO_FOLDER_NAME = 'Rishi-Varsha Wedding Photos';

const RSVP_HEADERS = ['Updated', 'ID', 'Name', 'Phone', 'Guests', 'Side', 'Events', 'Mode', 'Arrival date', 'Arrival time', 'Arriving via', 'Train/Flight',
  'Departing via', 'Departure date', 'Departure time', 'Dep train/flight', 'Hotel', 'Notes', 'Dep mode'];
const DEPART = { local: 'Local / own vehicle', train: 'Train ← Nagpur Junction (NGP)', itwari: 'Train ← Itwari Junction (ITR)', flight: 'Flight ← Nagpur Airport (NAG)' };
const ARRIVAL = { local: 'Local / own vehicle', train: 'Train → Nagpur Junction (NGP)', itwari: 'Train → Itwari Junction (ITR)', flight: 'Flight → Nagpur Airport (NAG)' };
const WISH_HEADERS = ['Time', 'Name', 'Wish'];
const PHOTO_HEADERS = ['Time', 'Name', 'FileId'];

function sheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(headers); sh.setFrozenRows(1); }
  // columns added in later versions: insert each missing one at its place, so older rows line up
  let have = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0];
  headers.forEach((h, i) => {
    if (have.indexOf(h) !== -1) return;
    if (i < sh.getLastColumn()) sh.insertColumnBefore(i + 1); else if (sh.getMaxColumns() <= i) sh.insertColumnAfter(sh.getMaxColumns());
    sh.getRange(1, i + 1).setValue(h);
    have = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  });
  return sh;
}
function folder_() {
  const it = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER_NAME);
}
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function cell_(k, v) { // Sheets turns dates/times into Date objects; send them back as plain text
  if (!(v instanceof Date)) return v;
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  if (k === 'Arrival date') return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  if (k === 'Departure date') return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  if (k === 'Departure time') return Utilities.formatDate(v, tz, 'HH:mm');
  if (k === 'Arrival time') return Utilities.formatDate(v, tz, 'HH:mm');
  return v;
}
function row_(h, r) { return Object.fromEntries(h.map((k, i) => [k, cell_(k, r[i])])); }
function txt_(v) { return v ? "'" + v : ''; } // keep as text so Sheets doesn't convert it
function clean_(v, n) { return String(v == null ? '' : v).slice(0, n || 300); }

function doGet(e) {
  const a = (e.parameter.action || '');
  if (a === 'wishes') {
    const v = sheet_('Wishes', WISH_HEADERS).getDataRange().getValues().slice(1);
    return out_({ ok: true, wishes: v.reverse().slice(0, 300).map(r => ({ t: r[0], name: r[1], text: r[2] })) });
  }
  if (a === 'photos') {
    const v = sheet_('Photos', PHOTO_HEADERS).getDataRange().getValues().slice(1);
    return out_({ ok: true, photos: v.reverse().slice(0, 500).map(r => ({ t: r[0], name: r[1], id: r[2] })) });
  }
  if (a === 'guests') {
    const k = adminKey_();
    if (!k || e.parameter.key !== k) return out_({ ok: false, error: 'bad key' });
    const v = sheet_('RSVPs', RSVP_HEADERS).getDataRange().getValues();
    const h = v.shift();
    return out_({ ok: true, guests: v.map(r => row_(h, r)) });
  }
  if (a === 'rsvp') { // fetch own RSVP by device id
    const id = clean_(e.parameter.id, 64);
    const v = sheet_('RSVPs', RSVP_HEADERS).getDataRange().getValues();
    const h = v.shift();
    const row = v.find(r => r[1] === id);
    return out_({ ok: true, rsvp: row ? row_(h, row) : null });
  }
  return out_({ ok: true, hello: 'Rishi weds Varsha API' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    if (d.action === 'rsvp') {
      const sh = sheet_('RSVPs', RSVP_HEADERS);
      const id = clean_(d.id, 64);
      const row = [new Date(), id, clean_(d.name, 100), clean_(d.phone, 30), Number(d.count) || 1, clean_(d.side, 40),
        clean_((d.events || []).join(', '), 200), clean_(d.mode, 10), txt_(clean_(d.date, 10)), txt_(clean_(d.time, 10)),
        ARRIVAL[d.mode] || clean_(d.mode, 40), clean_(d.num, 60),
        d.dmode ? (DEPART[d.dmode] || clean_(d.dmode, 40)) : '', txt_(clean_(d.ddate, 10)), txt_(clean_(d.dtime, 10)), clean_(d.dnum, 60),
        d.hotel ? 'Yes' : 'No', clean_(d.note, 600), clean_(d.dmode, 10)];
      const ids = sh.getRange(1, 2, sh.getLastRow(), 1).getValues().map(r => r[0]);
      const at = ids.indexOf(id);
      if (id && at > 0) sh.getRange(at + 1, 1, 1, row.length).setValues([row]);
      else sh.appendRow(row);
      return out_({ ok: true });
    }
    if (d.action === 'wish') {
      if (!d.name || !d.text) return out_({ ok: false, error: 'missing' });
      sheet_('Wishes', WISH_HEADERS).appendRow([new Date(), clean_(d.name, 100), clean_(d.text, 600)]);
      return out_({ ok: true });
    }
    if (d.action === 'photo') {
      const m = String(d.data || '').match(/^data:(image\/(jpeg|png|webp));base64,(.+)$/);
      if (!m) return out_({ ok: false, error: 'not an image' });
      const bytes = Utilities.base64Decode(m[3]);
      if (bytes.length > 8 * 1024 * 1024) return out_({ ok: false, error: 'too big' });
      const name = clean_(d.name, 60) || 'Guest';
      const file = folder_().createFile(Utilities.newBlob(bytes, m[1], name + '-' + Date.now() + '.' + m[2]));
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      sheet_('Photos', PHOTO_HEADERS).appendRow([new Date(), name, file.getId()]);
      return out_({ ok: true, id: file.getId() });
    }
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
