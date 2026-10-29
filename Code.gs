/**
 * בום דמוקרטי – backend ל-Google Sheets
 * ----------------------------------------
 * התקנה (פעם אחת, ~5 דקות):
 * 1. פתחו גיליון Google חדש בשם "בום דמוקרטי – הרשמות".
 * 2. תפריט: תוספים (Extensions) → Apps Script. מחקו את התוכן והדביקו את הקובץ הזה.
 * 3. שנו את ADMIN_KEY למטה לקוד שתרצו (זה קוד המארגנים הראשוני).
 * 4. פריסה (Deploy) → New deployment → סוג: Web app
 *    Execute as: Me   |   Who has access: Anyone
 *    אשרו הרשאות. העתיקו את כתובת ה-Web app.
 * 5. ב-index.html הדביקו את הכתובת ב-API_URL והעלו ל-GitHub Pages.
 *
 * הגיליון מתמלא אוטומטית: "הרשמות" (שורה לכל הרכב – נוח להדפסה) ו-"לוח" (סדר ההופעות).
 * לשינוי קוד המארגנים אחרי ההתקנה: מסך "פרטי האירוע" בממשק המארגנים.
 */
var ADMIN_KEY = "boom2027";

function getStore_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName("_state") || ss.insertSheet("_state");
  if (sh.getLastRow() === 0) {
    sh.getRange("A1:B4").setValues([["key","json"],["registrations","[]"],["schedule","[]"],["settings","{}"]]);
    sh.hideSheet();
  }
  var rows = sh.getRange(2, 1, 3, 2).getValues();
  var out = {};
  rows.forEach(function(r){ try { out[r[0]] = JSON.parse(r[1] || (r[0]==="settings" ? "{}" : "[]")); } catch(e){ out[r[0]] = r[0]==="settings" ? {} : []; } });
  if (!out.settings.adminKey) out.settings.adminKey = ADMIN_KEY;
  return out;
}
function putStore_(store) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("_state");
  sh.getRange(2, 2, 3, 1).setValues([[JSON.stringify(store.registrations)],[JSON.stringify(store.schedule)],[JSON.stringify(store.settings)]]);
  renderSheets_(store);
}

function renderSheets_(store) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var reg = ss.getSheetByName("הרשמות") || ss.insertSheet("הרשמות");
  reg.clear();
  var rows = [["בית ספר","איש קשר","נייד","מלווה ביום האירוע","מס' הרכבים","הרכב","הרכב כלים","הערות","נרשם ב"]];
  store.registrations.forEach(function(r){
    (r.ensembles || []).forEach(function(e, i){
      rows.push([r.school, r.contact, r.phone, r.chaperone, r.ensembles.length, e.name || ("הרכב " + (i+1)), e.instruments, r.notes || "", r.ts ? new Date(r.ts) : ""]);
    });
  });
  reg.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  reg.getRange(1, 1, 1, rows[0].length).setFontWeight("bold");
  reg.setRightToLeft(true); reg.setFrozenRows(1);

  var sch = ss.getSheetByName("לוח") || ss.insertSheet("לוח");
  sch.clear();
  var byKey = {};
  store.registrations.forEach(function(r){ (r.ensembles||[]).forEach(function(e,i){ byKey[r.id + ":" + i] = {r:r, e:e, name:e.name || ("הרכב " + (i+1))}; }); });
  var srows = [["#","שעה","הרכב","בית ספר","הרכב כלים","מלווה","נייד","להצגה","דקות","מצב"]];
  var st = store.settings; var t = toMin_(st.startTime || "09:30");
  store.schedule.forEach(function(s, i){
    var x = byKey[s.key]; if (!x) return;
    var dur = Number(s.dur) || Number(st.slotMin) || 12;
    srows.push([i+1, fromMin_(t), x.name, x.r.school, x.e.instruments, x.r.chaperone, x.r.phone, s.intro || "", dur, s.status || ""]);
    t += dur + (Number(st.changeMin) || 0);
  });
  sch.getRange(1, 1, srows.length, srows[0].length).setValues(srows);
  sch.getRange(1, 1, 1, srows[0].length).setFontWeight("bold");
  sch.setRightToLeft(true); sch.setFrozenRows(1);
}
function toMin_(s){ var p = String(s).split(":"); return Number(p[0])*60 + Number(p[1]||0); }
function fromMin_(m){ m = ((m%1440)+1440)%1440; var h = Math.floor(m/60), mm = m%60; return (h<10?"0":"")+h+":"+(mm<10?"0":"")+mm; }

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var store = getStore_();
  var pub = JSON.parse(JSON.stringify(store.settings)); delete pub.adminKey;
  // adminKey is sent only so the page can validate the organizer code locally; writes are still checked server-side.
  return json_({ registrations: store.registrations, schedule: store.schedule, settings: Object.assign(pub, {adminKey: store.settings.adminKey}) });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var body = JSON.parse(e.postData.contents || "{}");
    var store = getStore_();
    if (body.action === "register") {
      var d = body.data || {};
      if (!d.school || !d.contact || !d.phone) return json_({error: "חסרים פרטים"});
      d.id = d.id || ("r" + Date.now().toString(36));
      d.ts = d.ts || new Date().toISOString();
      store.registrations.push(d);
      putStore_(store);
      return json_({ok: true, id: d.id});
    }
    if (body.action === "admin") {
      if (body.key !== store.settings.adminKey) return json_({error: "קוד מארגנים שגוי"});
      if (body.settings) store.settings = body.settings;
      if (body.schedule) store.schedule = body.schedule;
      if (body.deleteId) {
        store.registrations = store.registrations.filter(function(r){ return r.id !== body.deleteId; });
        store.schedule = store.schedule.filter(function(s){ return s.key.indexOf(body.deleteId + ":") !== 0; });
      }
      putStore_(store);
      return json_({ok: true});
    }
    return json_({error: "פעולה לא מוכרת"});
  } catch (err) {
    return json_({error: String(err)});
  } finally {
    lock.releaseLock();
  }
}
