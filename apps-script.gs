/**
 * DIMED — приймання заявок з форми запису на сайті + перевірка вільного часу.
 *
 * ЯК ПІДКЛЮЧИТИ:
 * 1. Створіть нову Google Таблицю (sheets.google.com -> Blank spreadsheet).
 * 2. Перейменуйте перший аркуш на "Заявки" (або залиште "Sheet1" —
 *    тоді змініть SHEET_NAME нижче на "Sheet1").
 * 3. У меню таблиці: Розширення (Extensions) -> Apps Script.
 * 4. Видаліть весь приклад-код і вставте замість нього весь цей файл.
 * 5. Збережіть проєкт (значок дискети), назвіть його, наприклад, "dimed-booking".
 * 6. Натисніть "Розгорнути" (Deploy) -> "Нове розгортання" (New deployment).
 *    - Тип: "Веб-застосунок" (Web app)
 *    - Execute as: Me (ваш акаунт)
 *    - Who has access: Anyone (це потрібно, щоб сайт міг і надсилати, і читати дані)
 * 7. Натисніть "Розгорнути" (Deploy), авторизуйте доступ (Google попередить
 *    про непідтверджений застосунок — це нормально, це ваш власний скрипт:
 *    "Додатково" -> "Перейти на dimed-booking (небезпечно)" -> Дозволити).
 * 8. Скопіюйте URL веб-застосунку виду:
 *    https://script.google.com/macros/s/XXXXXXXXXXXXXXXXXXXX/exec
 * 9. Вставте цей URL у index.html замість:
 *    const SCRIPT_URL = "https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec";
 *
 * Якщо пізніше зміните код скрипта — потрібно оновити ІСНУЮЧЕ розгортання:
 * Deploy -> Manage deployments -> значок олівця ✏️ -> Version: New version ->
 * Deploy. Якщо замість цього створити зовсім нове розгортання, URL зміниться
 * і його доведеться знову вставляти в index.html.
 *
 * ЯК ЦЕ ПРАЦЮЄ:
 * - doPost() спрацьовує, коли клієнт надсилає форму на сайті — додає новий
 *   рядок у таблицю "Заявки".
 * - doGet() спрацьовує, коли сайт запитує вільний час на конкретну дату —
 *   повертає список уже заброньованих послуг/часу на цю дату у форматі
 *   JSON, а сайт сам вираховує, які слоти ще вільні (з урахуванням
 *   тривалості кожної послуги + часу на підготовку кабінету).
 */

const SHEET_NAME = "Заявки";

function doPost(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME)
    || SpreadsheetApp.getActiveSpreadsheet().insertSheet(SHEET_NAME);

  // Додаємо заголовки, якщо аркуш порожній
  if (sheet.getLastRow() === 0) {
    sheet.appendRow([
      "Дата надходження", "Ім'я", "Телефон", "Послуга",
      "Бажана дата", "Зручний час", "Спосіб звʼязку", "Коментар"
    ]);
  }

  let data = {};
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    data = e.parameter; // запасний варіант
  }

  sheet.appendRow([
    new Date(),
    data.name || "",
    data.phone || "",
    data.service || "",
    data.date || "",
    data.time || "",
    data["contact-method"] || "",
    data.comment || ""
  ]);

  return ContentService
    .createTextOutput(JSON.stringify({ status: "ok" }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);

  if (!sheet || sheet.getLastRow() < 2) {
    return ContentService
      .createTextOutput(JSON.stringify({ bookings: [] }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const requestedDate = e.parameter.date; // напр. "2026-07-20"
  const values = sheet.getDataRange().getValues();
  const headers = values[0];

  const idxDate = headers.indexOf("Бажана дата");
  const idxTime = headers.indexOf("Зручний час");
  const idxService = headers.indexOf("Послуга");

  const bookings = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    let cellDate = row[idxDate];
    let dateStr;

    if (Object.prototype.toString.call(cellDate) === "[object Date]") {
      dateStr = Utilities.formatDate(cellDate, Session.getScriptTimeZone(), "yyyy-MM-dd");
    } else {
      dateStr = String(cellDate || "").trim();
    }

    if (!requestedDate || dateStr === requestedDate) {
      bookings.push({
        date: dateStr,
        service: row[idxService],
        time: row[idxTime]
      });
    }
  }

  return ContentService
    .createTextOutput(JSON.stringify({ bookings }))
    .setMimeType(ContentService.MimeType.JSON);
}
