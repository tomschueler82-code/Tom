/**
 * Road to Vlieland: backend for the shared leaderboard.
 * Paste this whole file into Google Apps Script (see SETUP.md).
 */

// Leave this empty ("") so that everybody who visits the site can see the leaderboard and join it.
// Or choose a secret word and share it only with the people you want to allow.
const CLUB_CODE = "";

// The most people that can be on the leaderboard (protects your sheet against spam).
const MAX_PEOPLE = 200;

const SHEET_NAME = "runs";
const TYPES = ["Easy", "Tempo", "Long", "Race / test"];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange("A:F").setNumberFormat("@"); // plain text, so Sheets never turns ids or dates into other types
    sh.appendRow(["id", "token", "name", "race", "runs", "updated"]);
  }
  return sh;
}

function allowed_(code) {
  return !CLUB_CODE || code === CLUB_CODE;
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function parse_(s) {
  try { const v = JSON.parse(s); return Array.isArray(v) ? v : []; } catch (e) { return []; }
}

function clean_(r) {
  if (!r || !/^\d{4}-\d{2}-\d{2}$/.test(String(r.date))) return null;
  const km = Number(r.km), sec = Number(r.sec), hr = parseInt(r.hr, 10) || null;
  if (!(km > 0 && km <= 250) || !(sec > 0 && sec <= 86400)) return null;
  return {
    date: String(r.date),
    km: Math.round(km * 100) / 100,
    sec: Math.round(sec),
    type: TYPES.indexOf(r.type) >= 0 ? r.type : "Easy",
    hr: hr && hr >= 30 && hr <= 230 ? hr : null
  };
}

// Everybody (with the club code, if you set one) can read the leaderboard.
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!allowed_(p.club)) return out_({ ok: false, error: "bad_club" });
  const rows = sheet_().getDataRange().getValues();
  rows.shift();
  const people = rows.filter(function (r) { return r[0]; }).map(function (r) {
    return { id: String(r[0]), name: String(r[2]), race: String(r[3]), runs: parse_(r[4]), updated: String(r[5]) };
  });
  return out_({ ok: true, people: people });
}

// Each person can only change their own row (they need their secret token).
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: "bad_json" }); }
  if (!allowed_(b.club)) return out_({ ok: false, error: "bad_club" });
  if (!/^[a-z0-9]{8,40}$/i.test(b.id || "") || !/^[a-z0-9]{16,64}$/i.test(b.token || "")) {
    return out_({ ok: false, error: "bad_id" });
  }
  const runs = (Array.isArray(b.runs) ? b.runs : []).slice(0, 500).map(clean_).filter(Boolean);
  while (JSON.stringify(runs).length > 48000) runs.pop(); // a spreadsheet cell holds about 50,000 characters
  const name = String(b.name || "Runner").slice(0, 24);
  const race = /^\d{4}-\d{2}-\d{2}$/.test(b.race || "") ? b.race : "";

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const data = sh.getDataRange().getValues();
    let row = -1;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === b.id) { row = i + 1; break; }
    }
    const rec = [b.id, b.token, name, race, JSON.stringify(runs), new Date().toISOString()];
    if (row === -1) {
      if (data.length - 1 >= MAX_PEOPLE) return out_({ ok: false, error: "full" });
      sh.appendRow(rec);
    } else {
      if (String(data[row - 1][1]) !== b.token) return out_({ ok: false, error: "bad_token" });
      sh.getRange(row, 1, 1, 6).setValues([rec]);
    }
    return out_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}
