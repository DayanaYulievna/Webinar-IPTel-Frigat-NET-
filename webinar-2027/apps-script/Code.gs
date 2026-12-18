/**
 * Вебінар «Бізнес у 2027»: приймає реєстрації зі сторінки, записує їх у Google Таблицю,
 * створює лид у Bitrix24 і надсилає учаснику лист із підтвердженням,
 * кнопкою «Додати в Google Календар» і файлом .ics.
 *
 * Підключення: див. README.md. Скрипт створюється з самої таблиці (Розширення → Apps Script).
 *
 * «Властивості скрипта» (Налаштування проєкту → Властивості скрипта):
 *   BITRIX_WEBHOOK      адреса вхідного вебхука, напр. https://портал.bitrix24.ua/rest/1/код/  (обов'язково для CRM)
 *   BITRIX_ASSIGNED_ID  id відповідального (необов'язково)
 */

// Посилання на прямий ефір. Вставте, коли буде готове, і зробіть нову версію розгортання.
const STREAM_URL = "";

const EVENT_TITLE = "Бізнес у 2027: до чого готуватися?";
const EVENT_START = "20261221T170000Z"; // 21.12.2026, 19:00 за Києвом (UTC+2)
const EVENT_END   = "20261221T180000Z"; // тривалість 1 година; змініть за потреби
const SENDER_NAME = "Frigat NET";
const LEAD_TITLE  = "Реєстрація на ефір «Бізнес у 2027»";
const NOTIFY_EMAIL = ""; // куди дублювати нові реєстрації (необов'язково)

const SHEET_NAME = "Реєстрації 2027";
const HEADERS = ["Час", "Ім'я", "Email", "Телефон", "Сфера бізнесу", "Сторінка", "Bitrix24", "Лист"];

function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const name = clean(d.name), email = clean(d.email);
    if (!name || !/^\S+@\S+\.\S+$/.test(email)) return json({ ok: false, error: "bad input" });

    const sh = getSheet();
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    let row;
    try {
      sh.appendRow([new Date(), name, email, "'" + clean(d.phone), clean(d.industry), clean(d.page), "", ""]);
      row = sh.getLastRow();
    } finally { lock.releaseLock(); }

    // Нижче помилки не повинні втратити заявку: вона вже в таблиці.
    sh.getRange(row, 7).setValue(sendToBitrix(d));
    sh.getRange(row, 8).setValue(sendConfirmation(name, email));

    if (NOTIFY_EMAIL) {
      try {
        MailApp.sendEmail(NOTIFY_EMAIL, "Нова реєстрація: " + name,
          ["Ім'я: " + name, "Email: " + email, "Телефон: " + clean(d.phone), "Сфера: " + clean(d.industry)].join("\n"));
      } catch (err) {}
    }
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

function doGet() { return json({ ok: true, service: "webinar-2027" }); }

/* ---------- Bitrix24 ---------- */
function sendToBitrix(d) {
  const props = PropertiesService.getScriptProperties();
  const hook = (props.getProperty("BITRIX_WEBHOOK") || "").replace(/\/?$/, "/");
  if (hook === "/") return "не підключено";
  try {
    const fields = {
      TITLE: LEAD_TITLE,
      NAME: clean(d.name),
      EMAIL: [{ VALUE: clean(d.email), VALUE_TYPE: "WORK" }],
      SOURCE_ID: "WEB",
      COMMENTS: "Сфера бізнесу: " + clean(d.industry) + "\nСторінка: " + clean(d.page)
    };
    if (clean(d.phone)) fields.PHONE = [{ VALUE: clean(d.phone), VALUE_TYPE: "WORK" }];
    const assigned = props.getProperty("BITRIX_ASSIGNED_ID");
    if (assigned) fields.ASSIGNED_BY_ID = assigned;
    const r = UrlFetchApp.fetch(hook + "crm.lead.add.json", {
      method: "post", contentType: "application/json",
      payload: JSON.stringify({ fields: fields, params: { REGISTER_SONET_EVENT: "Y" } }),
      muteHttpExceptions: true
    });
    const j = JSON.parse(r.getContentText());
    return j.result ? "лид #" + j.result : "помилка: " + (j.error_description || r.getResponseCode());
  } catch (err) {
    return "помилка: " + String(err).slice(0, 120);
  }
}

/* ---------- Лист-підтвердження ---------- */
function sendConfirmation(name, email) {
  try {
    const cal = "https://calendar.google.com/calendar/render?action=TEMPLATE&text=" + encodeURIComponent(EVENT_TITLE) +
      "&dates=" + EVENT_START + "/" + EVENT_END +
      "&details=" + encodeURIComponent("Прямий ефір Frigat NET × Projekt V. " + STREAM_URL);
    const link = STREAM_URL
      ? '<p>Посилання на ефір: <a href="' + esc(STREAM_URL) + '">' + esc(STREAM_URL) + '</a></p>'
      : '<p>Посилання на ефір надішлемо окремим листом перед початком.</p>';
    const html =
      '<div style="font-family:Arial,sans-serif;max-width:560px;color:#0d1b3d;line-height:1.5">' +
      '<h2>Ви зареєструвалися на прямий ефір</h2>' +
      '<p>Вітаємо, ' + esc(name) + '!</p>' +
      '<p><b>' + esc(EVENT_TITLE) + '</b><br>21 грудня, 19:00 за Києвом</p>' +
      link +
      '<p><a href="' + cal + '" style="display:inline-block;background:#1f6bff;color:#fff;padding:12px 20px;border-radius:8px;text-decoration:none;font-weight:bold">Додати в Google Календар</a></p>' +
      '<p style="color:#566079;font-size:13px">У листі також є файл .ics для Apple Calendar та Outlook.</p>' +
      '<p>До зустрічі в ефірі!<br>Команда ' + esc(SENDER_NAME) + '</p></div>';
    const ics = Utilities.newBlob(buildIcs(), "text/calendar", "webinar.ics");
    MailApp.sendEmail({
      to: email,
      subject: "Ви зареєстровані: " + EVENT_TITLE + " (21 грудня, 19:00)",
      htmlBody: html,
      name: SENDER_NAME,
      attachments: [ics]
    });
    return "надіслано";
  } catch (err) {
    return "помилка: " + String(err).slice(0, 120);
  }
}

function buildIcs() {
  return ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Frigat NET//Webinar//UK", "METHOD:PUBLISH", "BEGIN:VEVENT",
    "UID:webinar-2027-" + EVENT_START + "@frigat.net",
    "DTSTAMP:" + Utilities.formatDate(new Date(), "UTC", "yyyyMMdd'T'HHmmss'Z'"),
    "DTSTART:" + EVENT_START, "DTEND:" + EVENT_END,
    "SUMMARY:" + EVENT_TITLE,
    "DESCRIPTION:Прямий ефір Frigat NET × Projekt V. " + (STREAM_URL ? "Посилання: " + STREAM_URL : ""),
    STREAM_URL ? "URL:" + STREAM_URL : "",
    "BEGIN:VALARM", "TRIGGER:-PT30M", "ACTION:DISPLAY", "DESCRIPTION:Ефір починається через 30 хвилин", "END:VALARM",
    "END:VEVENT", "END:VCALENDAR"].filter(Boolean).join("\r\n");
}

/* ---------- Нагадування (запустіть вручну один раз, коли готове посилання) ---------- */
// Розсилка всім зареєстрованим із посиланням на ефір. Запускається вручну: Виконати → remindAll.
function remindAll() {
  const rows = getSheet().getDataRange().getValues().slice(1);
  rows.forEach(function (r) {
    if (!r[2]) return;
    MailApp.sendEmail({
      to: r[2], name: SENDER_NAME,
      subject: "Сьогодні о 19:00 ефір «" + EVENT_TITLE + "»",
      htmlBody: "<p>Нагадуємо: сьогодні о 19:00 за Києвом.</p><p>Посилання: <a href=\"" + esc(STREAM_URL) + "\">" + esc(STREAM_URL) + "</a></p>"
    });
  });
}

/* ---------- Допоміжне ---------- */
function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(SHEET_NAME); sh.appendRow(HEADERS); sh.setFrozenRows(1); }
  return sh;
}
function clean(v) { return String(v == null ? "" : v).trim().slice(0, 500); }
function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
