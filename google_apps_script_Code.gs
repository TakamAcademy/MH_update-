/**
 * মাদ্রাসাতুল হাদিস পোর্টাল — Google Sheets Cloud Sync (Apps Script)
 * ব্যবহার:
 * 1. একটি নতুন Google Sheet খুলুন।
 * 2. Extensions -> Apps Script-এ যান।
 * 3. আগের কোড মুছে এই পুরো কোডটি পেস্ট করে Save করুন।
 * 4. নিচের SECRET_TOKEN নিজের মতো পরিবর্তন করে নিন (config.js-এও একই টোকেন দিন)।
 * 5. Deploy -> New deployment -> Web app -> Execute as: Me -> Who has access: Anyone -> Deploy।
 * 6. প্রাপ্ত Web App URL (https://script.google.com/macros/s/.../exec) কপি করে config.js-এ বসান।
 */

const SECRET_TOKEN = "MNB-2026-SECRET";
const SHEET_NAME = "PORTAL_DATA";
const CHUNK_SIZE = 45000; // Google Sheets-এর প্রতি সেলের ৫০,০০০ ক্যারেক্টার সীমা এড়াতে

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getDataSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange("A1:B1").setValues([["CHUNK_INDEX", "JSON_CHUNK"]]);
  }
  return sh;
}

function isTokenValid(token) {
  return String(token || "").trim() === SECRET_TOKEN;
}

function readStateFromSheet() {
  const sh = getDataSheet();
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return null;
  const rows = sh.getRange(2, 2, lastRow - 1, 1).getValues();
  const joined = rows.map(r => String(r[0] || "")).join("");
  if (!joined.trim()) return null;
  return JSON.parse(joined);
}

function writeStateToSheet(stateObj) {
  const sh = getDataSheet();
  const raw = JSON.stringify(stateObj);
  const chunks = [];
  for (let i = 0; i < raw.length; i += CHUNK_SIZE) {
    chunks.push([Math.floor(i / CHUNK_SIZE) + 1, raw.slice(i, i + CHUNK_SIZE)]);
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const lastRow = sh.getLastRow();
    if (lastRow >= 2) {
      sh.getRange(2, 1, lastRow - 1, 2).clearContent();
    }
    if (chunks.length) {
      sh.getRange(2, 1, chunks.length, 2).setValues(chunks);
    }
    sh.getRange("D1:E1").setValues([["LAST_UPDATED", new Date().toISOString()]]);
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = String(params.action || "ping").trim();
    const token = String(params.token || "").trim();

    if (!isTokenValid(token)) {
      return jsonOut({ ok: false, message: "ভুল Secret Token! config.js ও Apps Script-এর টোকেন মিলান।" });
    }

    if (action === "ping") {
      return jsonOut({ ok: true, message: "Google Sheets-এর সাথে সংযোগ সফল হয়েছে ✓" });
    }

    if (action === "pull") {
      const state = readStateFromSheet();
      if (!state) {
        return jsonOut({ ok: true, empty: true, message: "সার্ভারে এখনো কোনো ডেটা সংরক্ষিত নেই।" });
      }
      return jsonOut({ ok: true, empty: false, state: state });
    }

    return jsonOut({ ok: false, message: "অজানা GET action: " + action });
  } catch (err) {
    return jsonOut({ ok: false, message: "সার্ভার ত্রুটি: " + err.message });
  }
}

function doPost(e) {
  try {
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : "";
    const payload = JSON.parse(rawBody || "{}");
    const action = String(payload.action || "").trim();
    const token = String(payload.token || "").trim();

    if (!isTokenValid(token)) {
      return jsonOut({ ok: false, message: "ভুল Secret Token! config.js ও Apps Script-এর টোকেন মিলান।" });
    }

    if (action === "push") {
      if (!payload.state || typeof payload.state !== "object") {
        return jsonOut({ ok: false, message: "পাঠানো ডেটা সঠিক নয় (state পাওয়া যায়নি)।" });
      }
      writeStateToSheet(payload.state);
      return jsonOut({ ok: true, message: "সার্ভারে সফলভাবে সংরক্ষিত হয়েছে ✓" });
    }

    return jsonOut({ ok: false, message: "অজানা POST action: " + action });
  } catch (err) {
    return jsonOut({ ok: false, message: "সার্ভার ত্রুটি: " + err.message });
  }
}
