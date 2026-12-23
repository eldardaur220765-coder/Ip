const HEADERS = [
  "Дата и время","IP","Город","Регион","Страна",
  "Провайдер","Организация","Часовой пояс",
  "Источник перехода","Домен-источник","Страница"
];

function jsonp_(callback, payload) {
  const safeCallback = /^[A-Za-z_$][0-9A-Za-z_$\.]*$/.test(callback || "") ? callback : "";
  if (!safeCallback) {
    return ContentService.createTextOutput("Недопустимый callback")
      .setMimeType(ContentService.MimeType.TEXT);
  }
  return ContentService.createTextOutput(
    safeCallback + "(" + JSON.stringify(payload) + ");"
  ).setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const callback = p.callback || "";
  const action = p.action || "";
  const cache = CacheService.getScriptCache();

  if (action === "login") {
    const expected = PropertiesService.getScriptProperties().getProperty("ADMIN_PASSWORD");
    if (!expected || !p.password || p.password !== expected) {
      return jsonp_(callback, { ok:false, error:"Неверный пароль" });
    }
    const token = Utilities.getUuid();
    cache.put("admin_" + token, "1", 600);
    return jsonp_(callback, { ok:true, token:token, expiresIn:600 });
  }

  if (action === "list") {
    if (!p.token || cache.get("admin_" + p.token) !== "1") {
      return jsonp_(callback, { ok:false, error:"Сеанс истёк. Войдите снова." });
    }
    try {
      const rows = readRecentVisits_(200);
      return jsonp_(callback, { ok:true, rows:rows });
    } catch (err) {
      return jsonp_(callback, { ok:false, error:"Ошибка чтения журнала: " + err.message });
    }
  }

  return jsonp_(callback, { ok:false, error:"Неизвестный запрос" });
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents;
    if (!raw) return ContentService.createTextOutput("empty");
    const data = JSON.parse(raw);
    if (data.mode !== "visit") return ContentService.createTextOutput("ignored");
    const ip = clean_(data.ip, 64);
    if (!ip) return ContentService.createTextOutput("missing ip");

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sheet = getVisitsSheet_();
      sheet.appendRow([
        new Date(),
        ip,
        clean_(data.city, 100),
        clean_(data.region, 100),
        clean_(data.country, 100),
        clean_(data.isp, 160),
        clean_(data.org, 160),
        clean_(data.timezone, 100),
        clean_(data.source, 100),
        clean_(data.referrer, 180),
        clean_(data.page, 240)
      ]);
      pruneOldRows_(sheet);
    } finally {
      lock.releaseLock();
    }
    return ContentService.createTextOutput("ok");
  } catch (err) {
    console.error(err);
    return ContentService.createTextOutput("error");
  }
}

function setup() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty("ADMIN_PASSWORD")) {
    throw new Error("Сначала добавь ADMIN_PASSWORD в Project Settings → Script properties.");
  }
  let id = props.getProperty("SPREADSHEET_ID");
  let spreadsheet;
  if (id) {
    spreadsheet = SpreadsheetApp.openById(id);
  } else {
    spreadsheet = SpreadsheetApp.create("IP Tracker — журнал посещений");
    props.setProperty("SPREADSHEET_ID", spreadsheet.getId());
  }
  let sheet = spreadsheet.getSheetByName("Visits");
  if (!sheet) sheet = spreadsheet.insertSheet("Visits");
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  Logger.log("Таблица журнала: " + spreadsheet.getUrl());
}

function readRecentVisits_(limit) {
  const sheet = getVisitsSheet_();
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const count = Math.min(limit, last - 1);
  const values = sheet.getRange(last - count + 1, 1, count, HEADERS.length).getValues();
  return values.reverse().map(row => ({
    time: row[0] instanceof Date ? row[0].toISOString() : String(row[0] || ""),
    ip: String(row[1] || ""),
    city: String(row[2] || ""),
    region: String(row[3] || ""),
    country: String(row[4] || ""),
    isp: String(row[5] || ""),
    org: String(row[6] || ""),
    timezone: String(row[7] || ""),
    source: String(row[8] || ""),
    referrer: String(row[9] || ""),
    page: String(row[10] || "")
  }));
}

function getVisitsSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");
  if (!id) throw new Error("Не выполнена функция setup().");
  const spreadsheet = SpreadsheetApp.openById(id);
  let sheet = spreadsheet.getSheetByName("Visits");
  if (!sheet) {
    sheet = spreadsheet.insertSheet("Visits");
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function pruneOldRows_(sheet) {
  const props = PropertiesService.getScriptProperties();
  const now = Date.now();
  const lastCleanup = Number(props.getProperty("LAST_CLEANUP") || 0);
  if (now - lastCleanup < 24 * 60 * 60 * 1000) return;
  const last = sheet.getLastRow();
  if (last >= 2) {
    const dates = sheet.getRange(2, 1, last - 1, 1).getValues();
    const cutoff = now - 30 * 24 * 60 * 60 * 1000;
    for (let i = dates.length - 1; i >= 0; i--) {
      const value = dates[i][0];
      if (value instanceof Date && value.getTime() < cutoff) {
        sheet.deleteRow(i + 2);
      }
    }
  }
  props.setProperty("LAST_CLEANUP", String(now));
}

function clean_(value, maxLength) {
  return String(value == null ? "" : value).replace(/[\u0000-\u001F\u007F]/g, " ").trim().slice(0, maxLength);
}
