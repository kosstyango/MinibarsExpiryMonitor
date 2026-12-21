// Spreadsheet column indexes (zero-based)
const FIRST_PRODUCT_COLUMN = 2;
const LAST_PRODUCT_COLUMN = 11;

// Columns I and J contain Georgian wines with production
// dates instead of expiration dates.
// Excluded until the shelf life is officially confirmed.
const SKIPPED_COLUMNS = [8, 9];

function checkMinibarExpiration() {
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = PropertiesService.getScriptProperties().getProperty("SHEET_NAME");
  const sheet = ss.getSheetByName(sheetName);
    if (!sheet) { throw new Error("Inventory sheet not found: " + sheetName);}
  const data = sheet.getDataRange().getValues();
  
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const warningDays = PropertiesService.getScriptProperties().getProperty("WARNING_DAYS");
    if (!warningDays) { throw new Error("Parametr WARNING_DAYS not found);}
  let expiringItems = [];
  const maxRow = Math.min(21, data.length - 1);
  
  for (let r = 1; r <= maxRow; r++) {
    const row = data.at(r);
    const roomNumber = row.at(1);
    if (!roomNumber) continue;

for (let c = FIRST_PRODUCT_COLUMN; c <= LAST_PRODUCT_COLUMN; c++) {
  if (SKIPPED_COLUMNS.includes(c)) continue;
      const drinkName = data.at(0).at(c);
      const cellValue = row.at(c);
      const expDate = parseSmartDate(cellValue);

      if (expDate) {
        expDate.setHours(0, 0, 0, 0);
        const diffDays = Math.ceil((expDate - today) / (1000 * 60 * 60 * 24));

        if (diffDays <= warningDays) {
          const formattedDate = Utilities.formatDate(expDate, Session.getScriptTimeZone(), "dd.MM.yyyy");
          const status = diffDays < 0 
            ? `ПРОСРОЧЕНО на ${Math.abs(diffDays)} дн.` 
            : (diffDays === 0 ? `ИСТЕКАЕТ СЕГОДНЯ` : `осталось ${diffDays} дн.`);
          
          expiringItems.push(`• Номер ${roomNumber} | ${drinkName || "Напиток"} — до ${formattedDate} (${status})\n`);
        }
      }
    }
  }

  Logger.log("Найдено позиций: " + expiringItems.length);
  if (expiringItems.length > 0) {
    Logger.log(expiringItems.join("\n"));

    const email = PropertiesService.getScriptProperties().getProperty("RECIPIENT_EMAIL");
    if (!email) { throw new Error("RECIPIENT_EMAIL is not configured"); }

    const subject = `⚠️ Мини-бар: истекает срок годности (${expiringItems.length} поз.)`;
    const body = "Добрый день, рецепция!\n\nСписок напитков в мини-барах, у которых срок годности меньше 30 дней или уже истёк:\n\n" + expiringItems.join("") + 
      "\n\nИди и поменяй их сейчас же, а затем исправь даты в таблице Минибары Срок годности.\nКС";
    MailApp.sendEmail(email, subject, body);
    Logger.log("Письмо отправлено на " + email);
  }
}

function parseSmartDate(val) {
  if (!val) return null;
  if (val instanceof Date && !isNaN(val.getTime())) return new Date(val);
  
  if (typeof val === "string") {
    const parts = val.trim().split(/[\.\/\-]/);
    if (parts.length === 3) {
      const day = parseInt(parts.at(0), 10);
      const month = parseInt(parts.at(1), 10) - 1;
      let year = parseInt(parts.at(2), 10);
      if (year < 100) year += 2000;
      const d = new Date(year, month, day);
      if (!isNaN(d.getTime())) return d;
    }
  }
  return null;
}
